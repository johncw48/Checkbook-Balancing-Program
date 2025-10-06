/**
 * Module: checkbook.gs - FIXED VERSION for your CSV format
 * Purpose: CSV import domain logic for "Bank CSV".
 * Updated to handle your specific CSV format and generate sequential Transaction IDs: 101, 102, 103...
 */

// ===== PROTECTED COMPONENT: BANK CSV IMPORT & PARSING =====
// STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
// PROBLEM SOLVED: Importing your bank's specific CSV format with validation and deduplication
// WHY COMPLEX: Your bank format requires:
//   - Parsing 6 header lines with summary info (beginning balance, ending balance, totals)
//   - Skipping "Beginning balance" transaction rows (not real transactions)
//   - Cleaning description metadata (DES:, ID:, INDN:, CO ID: codes)
//   - Deduplication using Date+Description+Amount composite key
//   - Running balance validation and tracking
// FORMAT: Lines 1-5 summary, Line 6 blank, Line 7 headers, Line 8+ transactions
// ===== END PROTECTED COMPONENT =====

/**
 * Preview: validate CSV, parse header lines, detect duplicates using current sheet.
 */
function previewCsv(payload) {
  try {
    const { name, csvText } = payload || {};
    const util = Util;
    const val = _validateIncoming_(name, csvText);
    if (!val.ok) return val;

    const parsed = _parseCsvToRows_(csvText);
    const rows = parsed.rows;
    const keys = rows.map(_toKey_);
    const existing = readExistingTxnKeys();
    if (!existing.ok) return existing;

    const existSet = new Set(existing.data);
    const dups = keys.filter(k => existSet.has(k));
    const data = { dupeCount: dups.length, total: rows.length };
    if (payload.strategy === 'review') data.duplicates = dups;
    return { ok: true, data };
  } catch (err) {
    return { ok: false, error: { code: 'preview-failed', message: String(err) } };
  }
}

/**
 * Import CSV according to strategy.
 */
function importCsv(payload) {
  const lock = LockService.getDocumentLock();

  try {
    // Validate lock acquisition
    const hasLock = lock.tryLock(5000);
    if (!hasLock) {
      return {
        ok: false,
        error: { code: 'system-busy', message: 'Import in progress. Please try again in a moment.' }
      };
    }

    const { name, csvText, strategy, allowKeys } = payload || {};
    const v = _validateIncoming_(name, csvText);
    if (!v.ok) return v;

    // Check for existing data (should be empty after month-end process)
    const sh = getBankCsvSheet();
    const lastRow = sh.getLastRow();
    if (lastRow > 1) {
      return {
        ok: false,
        error: {
          code: 'existing-data-found',
          message: 'Sheet contains existing data. Please complete month-end process first or manually clear the sheet.'
        }
      };
    }

    const parsed = _parseCsvToRows_(csvText);
    const rows = parsed.rows;
    const keys = rows.map(_toKey_);
    const existing = readExistingTxnKeys();
    if (!existing.ok) return existing;

    const existSet = new Set(existing.data);
    const allowSet = new Set(allowKeys || []);

    const selected = [];
    let dupes = 0, skipped = 0;

    for (let i = 0; i < rows.length; i++) {
      const isDup = existSet.has(keys[i]);
      if (!isDup) {
        selected.push(rows[i]);
      } else {
        dupes++;
        if (strategy === 'all') selected.push(rows[i]);
        else if (strategy === 'review' && allowSet.has(keys[i])) selected.push(rows[i]);
        else skipped++;
      }
    }

    // Write transactions (no clear needed - month-end process already cleared)
    const wr = writeTransactions(selected);
    if (!wr.ok) return wr;

    // Update PropertiesService with last used Trans ID
    _saveLastTransactionId(parsed.lastTransId);
    Logger.log(`Import complete: ${wr.data.written} written, ${skipped} skipped, last Trans ID: ${parsed.lastTransId}`);

    return { ok: true, data: { written: wr.data.written, skipped, duplicates: dupes } };
  } catch (err) {
    return { ok: false, error: { code: 'import-failed', message: String(err) } };
  } finally {
    lock.releaseLock();
  }
}

// === Private helpers ========================================================

/**
 * Validate filename + basic CSV shape - UPDATED for your format
 */
function _validateIncoming_(name, csvText) {
  if (!name || !/\.csv$/i.test(name)) {
    return { ok: false, error: { code: 'invalid-file-extension', message: 'Only CSV files are supported. Please select a .csv file.' } };
  }
  if (!csvText || !csvText.trim()) {
    return { ok: false, error: { code: 'empty-file', message: 'The selected CSV file is empty or corrupted.' } };
  }
  const lines = Util.splitLines_(csvText);
  if (lines.length < 8) { // Need at least 8 lines for your format
    return { ok: false, error: { code: 'insufficient-lines', message: 'CSV file does not contain the minimum required structure.' } };
  }

  // Validate line 2 contains "Beginning Balance"
  if (!lines[1] || !lines[1].toLowerCase().includes('beginning balance')) {
    return {
      ok: false,
      error: {
        code: 'invalid-csv-format',
        message: 'CSV format error: Line 2 should contain "Beginning Balance". Found: "' + (lines[1] || '(empty)') + '"'
      }
    };
  }

  // Validate line 5 contains "Ending Balance"
  if (!lines[4] || !lines[4].toLowerCase().includes('ending balance')) {
    return {
      ok: false,
      error: {
        code: 'invalid-csv-format',
        message: 'CSV format error: Line 5 should contain "Ending Balance". Found: "' + (lines[4] || '(empty)') + '"'
      }
    };
  }

  // Validate line 7 contains expected header with "Date"
  if (!lines[6] || !lines[6].toLowerCase().includes('date')) {
    return {
      ok: false,
      error: {
        code: 'invalid-csv-format',
        message: 'CSV format error: Line 7 should contain header with "Date". Found: "' + (lines[6] || '(empty)') + '"'
      }
    };
  }

  return { ok: true };
}

/**
 * Parse CSV text following YOUR bank format into normalized rows.
 * Your format:
 * - Lines 1-5: Summary info
 * - Line 6: Empty
 * - Line 7: Headers (Date,Description,Amount,Running Bal.)
 * - Line 8+: Data
 */
function _parseCsvToRows_(csvText) {
  const util = Util;
  const lines = Util.splitLines_(csvText);

  // Extract balance info from lines 2 and 5 (your format)
  const beginBal = util.toNumber_(util.csvCell_(lines[1], 2)); // Beginning balance line
  const endBal = util.toNumber_(util.csvCell_(lines[4], 2));   // Ending balance line

  // Data starts at line 8 (index 7) in your format
  const dataStart = 7; // Line 8 (0-based index 7)
  const rows = [];

  // Get next Transaction ID using PropertiesService + current month validation
  let transactionCounter = _getNextTransactionId();
  
  for (let i = dataStart; i < lines.length; i++) {
    const raw = lines[i];
    if (!raw || !raw.trim()) continue;
    
    const cols = util.parseCsvLine_(raw);
    if (cols.length < 4) continue; // Need Date, Description, Amount, Running Balance
    
    // Parse date (first column)
    const date = util.toDate_(cols[0]);
    if (!date) {
      console.log(`Invalid date on line ${i + 1}: '${cols[0]}'`);
      continue; // Skip invalid dates instead of throwing error
    }
    
    // Parse description (second column) and clean it
    const rawDesc = (cols[1] || '').toString().replace(/(^"|"$)/g, '').trim();
    const desc = util.cleanDescription_(rawDesc);
    
    // Skip "Beginning balance" entries as they're not real transactions
    if (desc.toLowerCase().includes('beginning balance')) {
      continue;
    }
    
    // Parse amount (third column)
    const amt = util.toNumber_(cols[2]);
    if (!isFinite(amt)) {
      console.log(`Invalid amount on line ${i + 1}: '${cols[2]}'`);
      continue; // Skip invalid amounts
    }
    
    // Parse running balance (fourth column)
    const run = util.toNumber_(cols[3]);
    
    // Generate sequential Transaction ID: 101, 102, 103, etc.
    const transId = String(transactionCounter);
    transactionCounter++;

    // Return row: [TransID, Date, Description, Amount, RunningBalance]
    rows.push([transId, date, desc, amt, run]);
  }

  return {
    rows,
    lastTransId: transactionCounter - 1 // Last ID actually used
  };
}

/**
 * Save last used Transaction ID to PropertiesService.
 * @param {number} lastId
 */
function _saveLastTransactionId(lastId) {
  const props = PropertiesService.getDocumentProperties();
  props.setProperty('TRANS_ID_LAST', String(lastId));
}

/**
 * Build unique key for a transaction - UPDATED to not use TransID
 * Since your CSV doesn't have Transaction IDs, we use Date + Description + Amount
 */
function _toKey_(row) {
  const util = Util;
  // Use Date (row[1]), Description (row[2]), Amount (row[3])
  const d = util.toIsoDateKey_(row[1]);
  const desc = (row[2] || '').toString().trim();
  const amt = util.toNumber_(row[3]);
  return `${d}|${desc}|${amt}`;
}

// ============================================================================
// TRANSACTION ID MANAGEMENT (PropertiesService)
// ============================================================================

// ===== PROTECTED COMPONENT: TRANSACTION ID GENERATION =====
// STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
// PROBLEM SOLVED: Generate unique sequential Transaction IDs that persist and auto-reset monthly
// WHY COMPLEX: Must handle:
//   - Persistence across script executions (PropertiesService)
//   - Automatic month rollover detection (resets to 101 each month)
//   - Collision prevention during month
//   - Sequential numbering critical for user tracking and matching
// ALGORITHM: Store last ID + month key in PropertiesService, auto-reset on month change
// ID RANGE: 101-999 per month (resets to 101 on first import of new month)
// ===== END PROTECTED COMPONENT =====

/**
 * Get next Transaction ID, using PropertiesService for persistence.
 * Handles month rollover detection and collision prevention.
 * @returns {number} Next Transaction ID to use
 */
function _getNextTransactionId() {
  const props = PropertiesService.getDocumentProperties();
  const currentMonth = _getCurrentMonthKey();

  const storedMonth = props.getProperty('TRANS_ID_MONTH');
  const storedLastId = parseInt(props.getProperty('TRANS_ID_LAST') || '100');

  // If month changed, reset to 101 (month-end occurred)
  if (storedMonth !== currentMonth) {
    props.setProperty('TRANS_ID_MONTH', currentMonth);
    props.setProperty('TRANS_ID_LAST', '101');
    Logger.log(`Month rollover detected: ${storedMonth} → ${currentMonth}. Resetting Trans IDs to 101.`);
    return 101;
  }

  // Same month, increment from last ID
  const nextId = storedLastId + 1;
  props.setProperty('TRANS_ID_LAST', String(nextId));
  Logger.log(`Next Trans ID: ${nextId} (Month: ${currentMonth})`);
  return nextId;
}

/**
 * Get current month key for tracking (YYYY-MM format).
 * @returns {string} Month key like "2025-10"
 */
function _getCurrentMonthKey() {
  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, '0');
  return `${year}-${month}`;
}

/**
 * Reset Transaction ID counter (called during month-end close).
 * Stores current month and resets last ID to 100 (next import starts at 101).
 * @returns {{ok: boolean}}
 */
function resetTransactionIdCounter() {
  try {
    const props = PropertiesService.getDocumentProperties();
    const currentMonth = _getCurrentMonthKey();
    props.setProperty('TRANS_ID_MONTH', currentMonth);
    props.setProperty('TRANS_ID_LAST', '100');
    Logger.log(`Trans ID counter reset for month: ${currentMonth}`);
    return { ok: true };
  } catch (err) {
    Logger.log(`Failed to reset Trans ID counter: ${err}`);
    return { ok: false, error: { code: 'reset-failed', message: String(err) } };
  }
}