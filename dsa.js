/**
 * ============================================================
 *  dsa.js — Core Data Structures & Algorithms
 *  Excel Organizer & Cleaner
 * ============================================================
 *
 *  DSA Concepts Implemented:
 *  ─────────────────────────────────────────────────────────
 *  1. HashMap / HashSet  → detectDuplicates()   O(n)
 *  2. Dynamic Arrays     → all record storage   O(1) amortized
 *  3. Merge Sort         → mergeSort()          O(n log n)
 *  4. Linear Search      → findMissingValues()  O(n·m)
 *  5. Stack (LIFO)       → UndoStack class      O(1) push/pop
 *  6. Pattern matching   → detectInconsistent() O(n·m)
 * ============================================================
 */

'use strict';

/* ──────────────────────────────────────────────
   1. DYNAMIC ARRAY STORE
   All records live in a JavaScript array (dynamic array / ArrayList
   analog). JS arrays grow automatically (amortized O(1) push).
   ────────────────────────────────────────────── */

/**
 * Wraps raw rows with metadata for fast manipulation.
 * @param {Array<Array<string>>} rows  - raw 2D array of strings
 * @param {Array<string>}        headers
 * @returns {Array<Object>}  array of {id, data:[], flags:{}}
 */
function buildRecordStore(rows, headers) {
  // Dynamic Array: each element is an object stored contiguously
  return rows.map((row, idx) => ({
    id: idx,                  // stable identity
    data: [...row],           // copy into dynamic array slot
    originalIdx: idx,
    flags: {
      isDuplicate: false,
      isMissing: false,
      isInconsistent: false,
      missingCols: [],        // which column indices are missing
      inconsistentCols: [],   // which column indices are inconsistent
      duplicateOf: null       // index of first occurrence
    }
  }));
}


/* ──────────────────────────────────────────────
   2. HASH SET / HASH MAP — Duplicate Detection
   Time:  O(n)  — one pass, O(1) hash lookup per row
   Space: O(n)  — hash set stores row signatures
   ────────────────────────────────────────────── */

/**
 * Marks duplicate records using a HashSet of row-signatures.
 * A row signature is a canonical string join of its trimmed values.
 *
 * @param {Array<Object>} records  — the dynamic record store
 * @returns {number} count of duplicate rows found
 */
function detectDuplicates(records) {
  // HashMap: key → first occurrence index
  const seen = new Map();   // O(1) average lookup & insert
  let dupCount = 0;

  for (let i = 0; i < records.length; i++) {
    const rec = records[i];

    // Build a canonical key by joining trimmed, lower-cased values
    // This is our "hash key" (JS internally hashes string Map keys)
    const key = rec.data
      .map(v => String(v ?? '').trim().toLowerCase())
      .join('|§|');

    if (seen.has(key)) {
      // Duplicate found
      rec.flags.isDuplicate = true;
      rec.flags.duplicateOf = seen.get(key);   // points to first occurrence
      dupCount++;
    } else {
      // First occurrence — store in HashMap
      seen.set(key, i);
    }
  }

  return dupCount;
}


/* ──────────────────────────────────────────────
   3. LINEAR SEARCH — Missing Value Detection
   Time:  O(n·m)  — for each of n rows, scan m columns
   ────────────────────────────────────────────── */

/**
 * Linearly scans every cell to detect null / empty / "N/A" values.
 *
 * @param {Array<Object>} records
 * @returns {number} count of rows that have at least one missing value
 */
function findMissingValues(records) {
  const MISSING_PATTERNS = new Set([
    '', 'null', 'undefined', 'n/a', 'na', 'none', '-', '--', '?'
  ]);
  let missingRowCount = 0;

  for (let i = 0; i < records.length; i++) {       // O(n)
    const rec = records[i];
    const missingCols = [];

    for (let j = 0; j < rec.data.length; j++) {    // O(m) per row — Linear Search
      const val = String(rec.data[j] ?? '').trim().toLowerCase();
      if (MISSING_PATTERNS.has(val)) {
        missingCols.push(j);
      }
    }

    if (missingCols.length > 0) {
      rec.flags.isMissing = true;
      rec.flags.missingCols = missingCols;
      missingRowCount++;
    }
  }

  return missingRowCount;
}


/* ──────────────────────────────────────────────
   4. PATTERN ANALYSIS — Inconsistency Detection
   Time:  O(n·m) — scan every cell, compare to column type profile
   ────────────────────────────────────────────── */

/**
 * For each column, infers the dominant data type using a frequency map,
 * then marks rows where a cell contradicts that dominant type.
 *
 * Types: 'number' | 'date' | 'email' | 'phone' | 'text'
 *
 * @param {Array<Object>} records
 * @param {Array<string>} headers
 * @returns {number} count of inconsistent rows
 */
function detectInconsistencies(records, headers) {
  const colCount = headers.length;

  // Step 1: Infer dominant type per column using a frequency HashMap
  const colTypes = inferColumnTypes(records, colCount);

  // Step 2: Linear scan — flag cells that deviate from dominant type
  let incCount = 0;

  for (let i = 0; i < records.length; i++) {         // O(n)
    const rec = records[i];
    const incCols = [];

    for (let j = 0; j < colCount; j++) {             // O(m)
      const val = String(rec.data[j] ?? '').trim();
      if (val === '') continue;                       // skip empty (already caught by missing)

      const expectedType = colTypes[j];
      const actualType   = classifyCell(val);

      if (expectedType !== 'text' && actualType !== expectedType && actualType !== 'text') {
        incCols.push(j);
      }
    }

    if (incCols.length > 0) {
      rec.flags.isInconsistent = true;
      rec.flags.inconsistentCols = incCols;
      incCount++;
    }
  }

  return incCount;
}

/**
 * Infers the dominant type of each column.
 * Uses a frequency map (HashMap) for each column.
 * @returns {Array<string>} dominant type per column
 */
function inferColumnTypes(records, colCount) {
  const freqMaps = Array.from({ length: colCount }, () => new Map());

  for (let i = 0; i < records.length; i++) {
    const rec = records[i];
    for (let j = 0; j < colCount; j++) {
      const val = String(rec.data[j] ?? '').trim();
      if (val === '') continue;
      const t = classifyCell(val);
      freqMaps[j].set(t, (freqMaps[j].get(t) ?? 0) + 1);
    }
  }

  return freqMaps.map(map => {
    let dominant = 'text', max = 0;
    for (const [type, cnt] of map) {
      if (cnt > max) { max = cnt; dominant = type; }
    }
    return dominant;
  });
}

/**
 * Classifies a single cell value into a type.
 */
function classifyCell(val) {
  const trimmed = val.trim();
  if (/^-?\d+(\.\d+)?([eE][+-]?\d+)?$/.test(trimmed))           return 'number';
  if (/^\d{1,2}[\/\-\.]\d{1,2}[\/\-\.]\d{2,4}$/.test(trimmed)) return 'date';
  if (/^\d{4}[\/\-\.]\d{1,2}[\/\-\.]\d{1,2}$/.test(trimmed))   return 'date';
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmed))               return 'email';
  if (/^[\+\-\(\)\d\s]{7,15}$/.test(trimmed))                   return 'phone';
  return 'text';
}


/* ──────────────────────────────────────────────
   5. MERGE SORT — Sorting Records by Column
   Time:  O(n log n)  — divide and conquer
   Space: O(n)        — auxiliary arrays for merge
   ────────────────────────────────────────────── */

/**
 * Sorts an array of records by a given column index using Merge Sort.
 * Does NOT mutate the original array — returns a new sorted copy.
 *
 * @param {Array<Object>} records
 * @param {number}        colIdx    — column to sort by
 * @param {string}        dir       — 'asc' | 'desc'
 * @returns {Array<Object>}         sorted copy
 */
function mergeSort(records, colIdx, dir = 'asc') {
  if (records.length <= 1) return [...records];

  // ── Divide ──
  const mid   = Math.floor(records.length / 2);
  const left  = mergeSort(records.slice(0, mid), colIdx, dir);
  const right = mergeSort(records.slice(mid),     colIdx, dir);

  // ── Conquer (merge) ──
  return mergeSortedHalves(left, right, colIdx, dir);
}

/**
 * Merges two sorted subarrays in O(n) time.
 */
function mergeSortedHalves(left, right, colIdx, dir) {
  const result = [];
  let l = 0, r = 0;

  while (l < left.length && r < right.length) {
    const cmp = compareValues(
      String(left[l].data[colIdx] ?? ''),
      String(right[r].data[colIdx] ?? '')
    );
    const pick = dir === 'asc' ? cmp <= 0 : cmp >= 0;

    if (pick) result.push(left[l++]);
    else      result.push(right[r++]);
  }

  // Append remaining elements
  while (l < left.length)  result.push(left[l++]);
  while (r < right.length) result.push(right[r++]);

  return result;
}

/**
 * Smart comparison: numeric if both look numeric, otherwise string.
 */
function compareValues(a, b) {
  const na = parseFloat(a), nb = parseFloat(b);
  if (!isNaN(na) && !isNaN(nb)) return na - nb;
  return a.localeCompare(b, undefined, { sensitivity: 'base' });
}


/* ──────────────────────────────────────────────
   6. STACK (LIFO) — Undo / Delete History
   Time:  O(1) push / pop
   ────────────────────────────────────────────── */

class UndoStack {
  constructor() {
    this._stack = [];   // underlying dynamic array used as a stack
  }

  /** Push a snapshot of deleted rows onto the stack. O(1) */
  push(deletedSnapshot) {
    this._stack.push(deletedSnapshot);
  }

  /** Pop last deletion batch for undo. O(1) */
  pop() {
    return this._stack.pop();
  }

  /** Peek at the top without removing. O(1) */
  peek() {
    return this._stack[this._stack.length - 1];
  }

  get isEmpty() { return this._stack.length === 0; }
  get size()    { return this._stack.length; }

  clear() { this._stack = []; }
}


/* ──────────────────────────────────────────────
   HELPER: Run all DSA analysis in one pass
   ────────────────────────────────────────────── */

/**
 * Master analysis function — runs all DSA algorithms.
 * @param {Array<Array<string>>} rows
 * @param {Array<string>}        headers
 * @returns {{ records, stats }}
 */
function analyzeData(rows, headers) {
  // Build dynamic array store
  const records = buildRecordStore(rows, headers);

  // Run DSA algorithms
  const dupCount  = detectDuplicates(records);
  const missCount = findMissingValues(records);
  const incCount  = detectInconsistencies(records, headers);

  const totalRows  = records.length;
  const invalidRows = records.filter(r =>
    r.flags.isDuplicate || r.flags.isMissing || r.flags.isInconsistent
  ).length;
  const validRows  = totalRows - invalidRows;

  return {
    records,
    stats: {
      totalRows,
      validRows,
      invalidRows,
      dupCount,
      missCount,
      incCount,
      colCount: headers.length
    }
  };
}

// Export symbols (accessed by app.js in same scope)
window.DSA = {
  buildRecordStore,
  detectDuplicates,
  findMissingValues,
  detectInconsistencies,
  mergeSort,
  UndoStack,
  analyzeData,
  classifyCell
};
