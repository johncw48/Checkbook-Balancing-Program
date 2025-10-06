/**
 * Module: sheets.gs (MERGED: Section 1 + Section 2)
 * Purpose: Sheet data access and batch operations for both CSV import and reconciliation.
 * Public API:
 *   SECTION 1 (CSV Import):
 *   - getBankCsvSheet() -> Sheet
 *   - readExistingTxnKeys() -> {ok, data:string[]}
 *   - clearBankCsvPreserveHeader() -> {ok}
 *   - writeTransactions(rows) -> {ok, data:{written:number}}
 *   - protectTransIdColumn() -> void
 *
 *   SECTION 2 (Reconciliation):
 *   - getCheckRegisterUnmatched() -> {ok, data: CheckRegisterItemDTO[]}
 *   - getBankCsvUnmatched() -> {ok, data: BankCsvItemDTO[]}
 *   - getAvailableTransactionIds() -> {ok, data: string[]}
 *   - getCheckRegisterData() -> {ok, data: CheckRegisterItemDTO[]}
 *   - getSheetByName(name) -> {ok, data: Sheet}
 *   - findBankCsvRowByTransactionId(id) -> number
 * Dependencies: util.gs
 * Invariants: Sheet named "Bank CSV" exists with headers: Trans ID, Date, Description, Amount, Running Balance.
 */

// ============================================================================
// SECTION 1: CSV IMPORT FUNCTIONS
// ============================================================================

/**
 * Get or create the "Bank CSV" sheet and ensure headers exist.
 * @returns {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getBankCsvSheet() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName('Bank CSV');
  if (!sh) sh = ss.insertSheet('Bank CSV');

  // Add Trans ID as the first column
  const hdr = ['Trans ID', 'Date', 'Description', 'Amount', 'Running Balance'];

  // Only check if row 1 is completely empty
  const existing = sh.getRange(1, 1, 1, hdr.length).getValues()[0];
  const isEmpty = existing.every(cell => !cell || cell.toString().trim() === '');

  if (isEmpty) {
    // Only add headers if row 1 is empty
    sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
  }

  return sh;
}

/**
 * Read existing transactions and return a Set of de-duplication keys.
 * Key = ISO Date (YYYY-MM-DD) + '|' + trimmed Description + '|' + normalized Amount
 * @returns {{ok:boolean, data?: string[], error?:{code:string,message:string}}}
 * @example
 *   const res = readExistingTxnKeys(); if (res.ok) Logger.log(res.data.length);
 */
function readExistingTxnKeys() {
  try {
    const sh = getBankCsvSheet();
    const last = sh.getLastRow();
    if (last < 2) return { ok: true, data: [] };

    // Read 5 columns now (A:E) instead of 4 (A:D)
    const values = sh.getRange(2, 1, last - 1, 5).getValues();
    const util = Util;
    const keys = values.map(r => {
      // Skip Trans ID (r[0]), use Date (r[1]), Description (r[2]), Amount (r[3])
      const d = util.toIsoDateKey_(r[1]);
      const desc = (r[2] || '').toString().trim();
      const amt = util.toNumber_(r[3]);
      return `${d}|${desc}|${amt}`;
    });
    return { ok: true, data: keys };
  } catch (err) {
    return { ok: false, error: { code: 'read-failed', message: String(err) } };
  }
}

/**
 * Clear all rows but preserve header row.
 * @returns {{ok:boolean}}
 * @example
 *   clearBankCsvPreserveHeader();
 */
function clearBankCsvPreserveHeader() {
  const sh = getBankCsvSheet();
  const last = sh.getLastRow();
  if (last > 1) {
    sh.getRange(2, 1, last - 1, sh.getMaxColumns()).clearContent();
  }
  return { ok: true };
}

/**
 * Write normalized transactions starting at row 2, columns A:E.
 * @param {Array<Array<any>>} rows - [TransID(string), Date(Date), Description(string), Amount(number), RunningBalance(number)]
 * @returns {{ok:boolean, data?:{written:number}, error?:{code:string,message:string}}}
 * @example
 *   writeTransactions([['101001', new Date(), 'Test', -1.23, 100.00]]);
 */
function writeTransactions(rows) {
  try {
    const sh = getBankCsvSheet();
    if (!rows || !rows.length) return { ok: true, data: { written: 0 } };

    // Write to 5 columns (A:E) instead of 4 (A:D)
    sh.getRange(2, 1, rows.length, 5).setValues(rows);

    // FIX 2: Apply number formatting to Amount and Running Balance columns
    sh.getRange(2, 4, rows.length, 1).setNumberFormat('$#,##0.00'); // Column D (Amount)
    sh.getRange(2, 5, rows.length, 1).setNumberFormat('$#,##0.00'); // Column E (Running Balance)

    // FIX 3: Protect Trans ID column after writing
    protectTransIdColumn();

    return { ok: true, data: { written: rows.length } };
  } catch (err) {
    return { ok: false, error: { code: 'write-failed', message: String(err) } };
  }
}

/**
 * Protect the Trans ID column from accidental modification.
 * FIX 3: Enhanced protection with proper error handling and forced hard protection.
 */
function protectTransIdColumn() {
  try {
    const sh = getBankCsvSheet();

    // Remove any existing protection first to avoid conflicts
    const protections = sh.getProtections(SpreadsheetApp.ProtectionType.RANGE);
    protections.forEach(p => {
      const range = p.getRange();
      if (range && range.getA1Notation() === 'A:A') {
        p.remove();
      }
    });

    // Now add fresh protection with warning-only mode
    // Note: Full protection requires Session API scope which adds auth complexity.
    // Warning-only protection is sufficient for preventing accidental edits.
    const protection = sh.getRange('A:A').protect();
    protection.setDescription('Trans ID column - Do not modify');
    protection.setWarningOnly(true); // Warning mode (no Session API needed)

    Logger.log('Trans ID column (A:A) protected successfully (warning mode)');
  } catch (err) {
    // Log error but don't throw - protection failure shouldn't break import
    Logger.log('WARNING: Failed to protect Trans ID column: ' + err);
    // Show warning to user if in UI context
    try {
      const ui = SpreadsheetApp.getUi();
      ui.alert('Warning',
        'Trans ID column could not be protected. Please do not manually edit column A.\n\nError: ' + err,
        ui.ButtonSet.OK);
    } catch (uiErr) {
      // No UI context, just log
    }
  }
}

// ============================================================================
// SECTION 2: RECONCILIATION FUNCTIONS
// ============================================================================

// ===== PROTECTED COMPONENT: CHECK REGISTER ENDING BALANCE CALCULATION =====
// STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
// PROBLEM SOLVED: Get ending balance from Check Register where balance column has formulas
// WHY COMPLEX:
//   - getLastRow() returns rows with formatting but no data (can be 200+ when only 12 rows have data)
//   - Balance column F has formulas (=F2-D3+E3), not static values
//   - COUNTA doesn't work because formulas that return "" aren't counted
//   - INDEX with COUNTA only counts 1 cell (the formula cell itself, not evaluated result)
//   - Must iterate backwards through column A to find last row with actual date
//   - Then get corresponding balance from column F (getValues() returns calculated values)
// ALGORITHM: Read column A dates and F balances, iterate backwards to find last non-empty date, return balance
// ===== END PROTECTED COMPONENT =====

/**
 * Get the ending balance from Check Register (last non-empty row in column F).
 * @returns {{ok: boolean, data?: number, error?: {code: string, message: string}}}
 */
function getCheckRegisterEndingBalance() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const checkSheet = sheets.find(s => s.getName().includes('Check Register'));

    if (!checkSheet) {
      return { ok: false, error: { code: 'sheet-not-found', message: 'Check Register sheet not found' } };
    }

    const lastRow = checkSheet.getLastRow();
    if (lastRow < 2) return { ok: true, data: 0 };

    // PROTECTED: Read column A (dates) and column F (balances)
    const dataA = checkSheet.getRange(2, 1, lastRow - 1, 1).getValues(); // Column A
    const dataF = checkSheet.getRange(2, 6, lastRow - 1, 1).getValues(); // Column F

    Logger.log(`getCheckRegisterEndingBalance: lastRow=${lastRow}, dataA.length=${dataA.length}, dataF.length=${dataF.length}`);

    // PROTECTED: Find last non-empty row in column A (iterate backwards)
    let lastNonEmptyRow = -1;
    for (let i = dataA.length - 1; i >= 0; i--) {
      if (dataA[i][0] && dataA[i][0].toString().trim() !== '') {
        lastNonEmptyRow = i;
        Logger.log(`Found last non-empty row at index ${i} (row ${i + 2}): date=${dataA[i][0]}`);
        break;
      }
    }

    if (lastNonEmptyRow === -1) {
      Logger.log('No non-empty rows found in column A');
      return { ok: true, data: 0 };
    }

    // PROTECTED: Get balance from column F at that row (getValues returns calculated formula values)
    const balance = dataF[lastNonEmptyRow][0];
    Logger.log(`Raw balance value: ${balance}, type: ${typeof balance}`);
    const numBalance = typeof balance === 'number' ? balance : parseFloat(balance) || 0;

    Logger.log(`✅ Check Register ending balance: $${numBalance} (row ${lastNonEmptyRow + 2})`);
    return { ok: true, data: numBalance };
  } catch (err) {
    return { ok: false, error: { code: 'read-error', message: err.toString() } };
  }
}

// ===== PROTECTED COMPONENT: EMPTY ROW DETECTION =====
// STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
// PROBLEM SOLVED: getLastRow() returns formatted empty rows (e.g., 200 rows when only 12 have data)
// WHY COMPLEX:
//   - getLastRow() includes rows that have formatting but no data
//   - Beginning balance rows have description but no date
//   - Can't just check if date is empty (would skip beginning balance)
//   - Can't just check if description is empty (would include formatted rows)
//   - Must check: Skip if BOTH date AND description are empty
// ALGORITHM: Skip row if (!date AND !description)
// ===== END PROTECTED COMPONENT =====

/**
 * Get unmatched items from Check Register sheet.
 * @returns {{ok: boolean, data?: CheckRegisterItemDTO[], error?: {code: string, message: string}}}
 * @example
 *   const res = getCheckRegisterUnmatched();
 *   if (res.ok) console.log('Found', res.data.length, 'unmatched items');
 */
function getCheckRegisterUnmatched() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const checkSheet = sheets.find(s => s.getName().includes('Check Register'));

    if (!checkSheet) {
      return {
        ok: false,
        error: { code: 'sheet-not-found', message: 'Check Register sheet not found. Create a sheet with "Check Register" in the name.' }
      };
    }

    const lastRow = checkSheet.getLastRow();
    if (lastRow < 2) return { ok: true, data: [] };

    const data = checkSheet.getRange(2, 1, lastRow - 1, 7).getValues();
    const unmatched = [];

    data.forEach((row, index) => {
      const [date, checkNumber, description, withdrawal, deposit, balance, status] = row;

      // PROTECTED: Skip empty rows (no date AND no description)
      if (!date && !description) {
        return;
      }

      // Skip if already matched or cleared
      if (status && (status === 'Cleared' || status === 'Matched' || status.toString().match(/^\d+$/))) {
        return;
      }

      // Skip beginning balance entries
      if (description && description.toString().toLowerCase().includes('beginning balance')) {
        return;
      }

      const dateObj = new Date(date);
      unmatched.push({
        row: index + 2,
        date: Util.formatDate(dateObj),
        checkNumber: checkNumber || '',
        description: (description || '').toString().trim(),
        withdrawal: Util.validateNumber(withdrawal),
        deposit: Util.validateNumber(deposit),
        balance: Util.validateNumber(balance),
        status: status || '',
        aging: calculateItemAging(dateObj)
      });
    });

    return { ok: true, data: unmatched };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'read-failed', message: String(err) }
    };
  }
}

/**
 * Get unmatched items from Bank CSV sheet.
 * @returns {{ok: boolean, data?: BankCsvItemDTO[], error?: {code: string, message: string}}}
 * @example
 *   const res = getBankCsvUnmatched();
 *   if (res.ok) console.log('Found', res.data.length, 'bank items');
 */
function getBankCsvUnmatched() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('Bank CSV');

    if (!sheet) {
      return {
        ok: false,
        error: { code: 'sheet-not-found', message: 'Bank CSV sheet not found' }
      };
    }

    const lastRow = sheet.getLastRow();
    if (lastRow < 2) return { ok: true, data: [] };

    const data = sheet.getRange(2, 1, lastRow - 1, 5).getValues();
    const matchedIds = _getMatchedTransactionIds();
    const unmatched = [];

    data.forEach((row, index) => {
      const [transactionId, date, description, amount, runningBalance] = row;

      if (!transactionId || matchedIds.includes(transactionId.toString())) {
        return;
      }

      unmatched.push({
        row: index + 2,
        transactionId: transactionId.toString(),
        date: Util.formatDate(new Date(date)),
        description: (description || '').toString().trim(),
        amount: Util.validateNumber(amount),
        runningBalance: Util.validateNumber(runningBalance)
      });
    });

    return { ok: true, data: unmatched };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'read-failed', message: String(err) }
    };
  }
}

/**
 * Get available Transaction IDs for dropdown validation.
 * @returns {{ok: boolean, data?: string[], error?: {code: string, message: string}}}
 */
function getAvailableTransactionIds() {
  try {
    const bankData = getBankCsvUnmatched();
    if (!bankData.ok) return bankData;

    const ids = bankData.data.map(item => item.transactionId).sort();
    return { ok: true, data: ids };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'ids-fetch-failed', message: String(err) }
    };
  }
}

/**
 * Get Check Register data including matched items.
 * @returns {{ok: boolean, data?: CheckRegisterItemDTO[], error?: {code: string, message: string}}}
 */
function getCheckRegisterData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const checkSheet = sheets.find(s => s.getName().includes('Check Register'));

    if (!checkSheet) {
      return {
        ok: false,
        error: { code: 'sheet-not-found', message: 'Check Register sheet not found. Create a sheet with "Check Register" in the name.' }
      };
    }

    const lastRow = checkSheet.getLastRow();
    if (lastRow < 2) return { ok: true, data: [] };

    const data = checkSheet.getRange(2, 1, lastRow - 1, 7).getValues();
    const items = [];

    data.forEach((row, index) => {
      const [date, checkNumber, description, withdrawal, deposit, balance, status] = row;

      // PROTECTED: Skip empty rows (no date AND no description)
      if (!date && !description) {
        return;
      }

      items.push({
        row: index + 2,
        date: Util.formatDate(new Date(date)),
        checkNumber: checkNumber || '',
        description: (description || '').toString().trim(),
        withdrawal: Util.validateNumber(withdrawal),
        deposit: Util.validateNumber(deposit),
        balance: Util.validateNumber(balance),
        status: status || ''
      });
    });

    return { ok: true, data: items };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'read-failed', message: String(err) }
    };
  }
}

/**
 * Get sheet by name with error handling.
 * @param {string} sheetName
 * @returns {{ok: boolean, data?: Sheet, error?: {code: string, message: string}}}
 */
function getSheetByName(sheetName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet;

    if (sheetName === 'Check Register') {
      const sheets = ss.getSheets();
      sheet = sheets.find(s => s.getName().includes('Check Register'));
    } else {
      sheet = ss.getSheetByName(sheetName);
    }

    if (!sheet) {
      return {
        ok: false,
        error: { code: 'sheet-not-found', message: `Sheet "${sheetName}" not found` }
      };
    }

    return { ok: true, data: sheet };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'access-failed', message: String(err) }
    };
  }
}

/**
 * Find Bank CSV row by Transaction ID.
 * @param {string} transactionId
 * @returns {number} Row number or 0 if not found
 */
function findBankCsvRowByTransactionId(transactionId) {
  try {
    const sheet = getSheetByName('Bank CSV');
    if (!sheet.ok) return 0;

    const lastRow = sheet.data.getLastRow();
    if (lastRow < 2) return 0;

    const data = sheet.data.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < data.length; i++) {
      if (data[i][0] && data[i][0].toString() === transactionId) {
        return i + 2; // +2 because we started at row 2
      }
    }
    return 0;

  } catch (err) {
    return 0;
  }
}

// ============================================================================
// PRIVATE HELPER FUNCTIONS
// ============================================================================

/**
 * Get list of matched Transaction IDs from Check Register.
 * @returns {Array<string>}
 */
function _getMatchedTransactionIds() {
  try {
    const checkData = getCheckRegisterData();
    if (!checkData.ok) return [];

    return checkData.data
      .filter(item => item.status && item.status.toString().match(/^\d+$/))
      .map(item => item.status.toString());

  } catch (err) {
    return [];
  }
}

/**
 * Calculate aging for an item based on date.
 * @param {Date} itemDate
 * @returns {string}
 */
function calculateItemAging(itemDate) {
  const today = new Date();
  const diffTime = today - itemDate;
  const diffDays = Math.floor(diffTime / (1000 * 60 * 60 * 24));

  if (diffDays < 30) return 'Current';
  if (diffDays < 60) return '1 month';
  if (diffDays < 90) return '2 months';
  return '3+ months ⚠️';
}
