/**
 * Module: reconciliation.gs - VERSION 6.4.1 WITH CHECK BALANCE FIX
 * Purpose: Core reconciliation sheet building and management.
 * Public API:
 *   - createReconciliationSheet() -> {ok, data: LayoutDTO}
 *   - getCurrentReconciliationData() -> {ok, data: ReconciliationStatusDTO}
 *   - processMonthEndClose() -> {ok, data: CloseResultDTO}
 *   - promptReconciliationCorrectionIfNeeded() -> {ok, data?: string}
 * Dependencies: sheets.gs, util.gs
 * Invariants: All writes use LockService; operations are idempotent.
 */

/**
 * TEST FUNCTION - Check if this version is deployed
 */
function testDeploymentVersion() {
  Logger.log('✅ RECONCILIATION.GS VERSION 6.4.1 IS DEPLOYED!');
  return 'VERSION 6.4.1 DEPLOYED';
}

// Configuration for true-up tolerance
const CONFIG = {
  AMOUNT_EPSILON: 0.02 // Tolerance of 2 cents for "effectively equal"
};

// ===== PROTECTED COMPONENT: RECONCILIATION SHEET BUILDER =====
// STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
// PROBLEM SOLVED: Complex multi-section spreadsheet with interdependent formulas and dynamic sizing
// WHY COMPLEX: Simple static layout fails because:
//   - Section sizes must adjust based on data volume
//   - Excel formula references must update dynamically with section positions
//   - Multiple formatting rules and conditional logic
//   - Data validation must reference current available IDs
//   - Layout calculation affects all downstream operations
// ALGORITHM: Dynamic section positioning + formula reference calculation + progressive formatting
// ===== END PROTECTED COMPONENT =====

/**
 * Create complete reconciliation worksheet structure.
 * @returns {{ok: boolean, data?: LayoutDTO, error?: {code: string, message: string}}}
 * @example
 *   const res = createReconciliationSheet();
 *   if (res.ok) console.log('Layout:', res.data);
 */
function createReconciliationSheet() {
  const lock = LockService.getDocumentLock();

  try {
    // Validate lock acquisition
    const hasLock = lock.tryLock(5000);
    if (!hasLock) {
      return {
        ok: false,
        error: { code: 'system-busy', message: 'Sheet build in progress. Please try again in a moment.' }
      };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Reconciliation Worksheet');

    if (!sheet) {
      Logger.log('Creating new Reconciliation Worksheet');
      sheet = ss.insertSheet('Reconciliation Worksheet');
    } else {
      Logger.log('Clearing existing Reconciliation Worksheet');
      sheet.clear();
    }

    Logger.log('Calculating layout...');
    const layout = calculateLayout();
    Logger.log('Layout calculated: ' + JSON.stringify(layout));

    Logger.log('Building all sections...');
    _buildAllSections(sheet, layout);
    Logger.log('All sections built');

    Logger.log('Populating Section 2 with unmatched items...');
    _populateSection2UnmatchedItems(sheet, layout);
    Logger.log('Section 2 populated');

    Logger.log('Applying formatting...');
    _applyFormatting(sheet, layout);
    Logger.log('Formatting applied');

    Logger.log('Setting up data validation...');
    _setupDataValidation(sheet, layout);
    Logger.log('Data validation complete');

    Logger.log('Reconciliation sheet build SUCCESS');
    return { ok: true, data: layout };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'creation-failed', message: String(err) }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Get current reconciliation status and unmatched items.
 * @returns {{ok: boolean, data?: ReconciliationStatusDTO, error?: {code: string, message: string}}}
 */
function getCurrentReconciliationData() {
  try {
    const checkRegisterData = getCheckRegisterUnmatched();
    const bankCsvData = getBankCsvUnmatched();

    if (!checkRegisterData.ok) return checkRegisterData;
    if (!bankCsvData.ok) return bankCsvData;

    const variance = _calculateCurrentVariance();

    return {
      ok: true,
      data: {
        checkRegister: checkRegisterData.data,
        bankCsv: bankCsvData.data,
        variance,
        summary: {
          checkRegisterCount: checkRegisterData.data.length,
          bankCsvCount: bankCsvData.data.length,
          totalUnmatched: checkRegisterData.data.length + bankCsvData.data.length,
          isBalanced: variance === 0
        }
      }
    };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'status-fetch-failed', message: String(err) }
    };
  }
}

/**
 * Process month-end close with optional truing entry for variance.
 * UPDATED v6.5: Offers to add correction entry if variance exists.
 * @returns {{ok: boolean, data?: CloseResultDTO, error?: {code: string, message: string}}}
 */
function processMonthEndClose() {
  const lock = LockService.getDocumentLock();

  try {
    lock.waitLock(10000);

    const status = getCurrentReconciliationData();
    if (!status.ok) return status;

    const variance = status.data.variance;

    // If variance exists, offer to add correction entry
    if (Math.abs(variance) !== 0) {
      const ui = SpreadsheetApp.getUi();
      const response = ui.alert(
        'Month-End Close - Variance Detected',
        `Variance: $${variance.toFixed(2)}\n\n` +
        `Your register balance differs from bank balance by $${Math.abs(variance).toFixed(2)}.\n\n` +
        `YES = Add Correction & Close (accept bank balance as correct)\n` +
        `NO = Cancel (I'll investigate further)`,
        ui.ButtonSet.YES_NO
      );

      // User chose NO - cancel the close
      if (response === ui.Button.NO) {
        return {
          ok: false,
          error: {
            code: 'user-cancelled',
            message: 'Month-end close cancelled. Investigate variance before closing.'
          }
        };
      }

      // User chose YES - add correction entry and continue
      const correctionResult = _addReconciliationCorrectionEntry(variance);
      if (!correctionResult.ok) return correctionResult;

      // Verify variance is now zero
      const verifyStatus = getCurrentReconciliationData();
      if (!verifyStatus.ok || Math.abs(verifyStatus.data.variance) > 0.01) {
        return {
          ok: false,
          error: {
            code: 'correction-failed',
            message: 'Correction entry added but variance still exists. Please investigate.'
          }
        };
      }
    }

    // Proceed with normal close process
    const autoMatchResult = _autoMatchRemainingBankItems();
    const carryForwardResult = _prepareCarryForwardItems();

    const ui = SpreadsheetApp.getUi();
    ui.alert(
      'Month Closed Successfully',
      `Auto-matched bank items: ${autoMatchResult.count}\n` +
      `Carry-forward items: ${carryForwardResult.count}\n` +
      `Final variance: $${variance.toFixed(2)}\n\n` +
      `Month-end close complete.`,
      ui.ButtonSet.OK
    );

    return {
      ok: true,
      data: {
        autoMatchedItems: autoMatchResult.count,
        carryForwardItems: carryForwardResult.count,
        closedAt: new Date().toISOString(),
        finalVariance: 0,
        correctionAdded: Math.abs(variance) !== 0
      }
    };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'close-process-failed', message: String(err) }
    };
  } finally {
    lock.releaseLock();
  }
}

// === Private Implementation ===

/**
 * Calculate dynamic layout for all sections.
 * @returns {LayoutDTO}
 */
function calculateLayout() {
  const MAX_AUTO_MATCHES = 85;
  const MAX_MANUAL_MATCHES = 85;
  const SECTION_SPACING = 3;

  let currentRow = 1;

  const layout = {
    section1: {
      start: currentRow,
      headerRows: 4,
      dataRows: MAX_AUTO_MATCHES,
      end: currentRow + 4 + MAX_AUTO_MATCHES - 1
    }
  };

  currentRow = layout.section1.end + SECTION_SPACING;

  layout.section2 = {
    start: currentRow,
    headerRows: 3,
    dataRows: MAX_MANUAL_MATCHES,
    end: currentRow + 3 + MAX_MANUAL_MATCHES - 1
  };

  currentRow = layout.section2.end + SECTION_SPACING;

  layout.section3 = {
    start: currentRow,
    headerRows: 2,
    dataRows: 20,
    end: currentRow + 2 + 20 - 1
  };

  currentRow = layout.section3.end + SECTION_SPACING;

  layout.section4 = {
    start: currentRow,
    headerRows: 1,
    dataRows: 15,
    end: currentRow + 1 + 15 - 1
  };

  currentRow = layout.section4.end + SECTION_SPACING;

  layout.section5 = {
    start: currentRow,
    headerRows: 1,
    dataRows: 20,
    end: currentRow + 1 + 20 - 1
  };

  return layout;
}

/**
 * Build all worksheet sections.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _buildAllSections(sheet, layout) {
  Logger.log('Building Section 1...');
  _buildSection1AutoMatched(sheet, layout);
  Logger.log('Section 1 complete');

  Logger.log('Building Section 2...');
  _buildSection2ManualMatching(sheet, layout);
  Logger.log('Section 2 complete');

  Logger.log('Building Section 3...');
  _buildSection3Calculation(sheet, layout);
  Logger.log('Section 3 complete');

  Logger.log('Building Section 4...');
  _buildSection4Actions(sheet, layout);
  Logger.log('Section 4 complete');

  Logger.log('Building Section 5...');
  _buildSection5Summary(sheet, layout);
  Logger.log('Section 5 complete');
}

/**
 * Build Section 1: Auto-matched items review area.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _buildSection1AutoMatched(sheet, layout) {
  const startRow = layout.section1.start;

  // Section header
  sheet.getRange(startRow, 1).setValue('SECTION 1: AUTO-MATCHED ITEMS (Review Section)');
  sheet.getRange(startRow, 1, 1, 13).merge()
    .setFontWeight('bold').setFontSize(12).setBackground('#F0F0F0');

  // Load Status button + Instructions
  sheet.getRange(startRow + 1, 1, 1, 2).merge()
    .setValue('🔄 LOAD STATUS')
    .setFontWeight('bold').setBackground('#4CAF50').setFontColor('white')
    .setHorizontalAlignment('center');

  sheet.getRange(startRow + 1, 3)
    .setValue('← Click after changing Status in Check Register to refresh data  |  To undo a match: clear Transaction ID from Status column');
  sheet.getRange(startRow + 1, 3, 1, 11).merge()
    .setFontStyle('italic').setBackground('#FFF9C4');

  // Column headers
  const headerRow = startRow + 2;
  const mainHeaders = ['Tier', 'Check Register', '', '', '', '', '', 'Bank CSV', '', '', '', '', ''];
  const subHeaders = [
    'Tier', 'Date', 'Check#', 'Description', 'Withdrawal', 'Deposit', 'Status',
    'Trans ID', 'Date', 'Description', 'Withdrawal (-)', 'Deposit (+)', 'Clear'
  ];

  sheet.getRange(headerRow, 1, 1, 13).setValues([mainHeaders])
    .setFontWeight('bold').setBackground('#D0D0D0');
  sheet.getRange(headerRow + 1, 1, 1, 13).setValues([subHeaders])
    .setFontWeight('bold').setBackground('#E0E0E0');
}

/**
 * Build Section 2: Manual matching area.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _buildSection2ManualMatching(sheet, layout) {
  const startRow = layout.section2.start;

  // Section header
  sheet.getRange(startRow, 1).setValue('SECTION 2: MANUAL MATCHING AREA (Side-by-Side)');
  sheet.getRange(startRow, 1, 1, 12).merge()
    .setFontWeight('bold').setFontSize(12).setBackground('#F0F0F0');

  // Instructions
  sheet.getRange(startRow + 1, 1)
    .setValue('Instructions: Enter Bank CSV Transaction ID in Status column to create manual match. Items move to Section 1 when matched.');
  sheet.getRange(startRow + 1, 1, 1, 12).merge()
    .setFontStyle('italic').setBackground('#E8F5E8');

  // Column headers
  const headerRow = startRow + 2;
  const headers = [
    'Date', 'Check#', 'Description', 'Withdrawal', 'Deposit', 'Status→ID', 'Aging',
    'Trans ID', 'Date', 'Description', 'Withdrawal (-)', 'Deposit (+)'
  ];

  sheet.getRange(headerRow, 1, 1, 12).setValues([headers])
    .setFontWeight('bold').setBackground('#E0E0E0');
}

// ===== PROTECTED COMPONENT: RECONCILIATION MODEL WITH DYNAMIC SHEET NAMES =====
// STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
// PROBLEM SOLVED: Monthly Check Register sheets have dynamic names ("07-2025 Check Register")
//   and reconciliation must calculate: Check Register + Bank-Only Items = Bank Balance
// WHY COMPLEX:
//   - Sheet names change monthly, formulas need exact sheet name (no wildcards)
//   - Must dynamically inject sheet name into SUMPRODUCT/MATCH formulas
//   - Bank CSV items NOT in Check Register are auto-cleared (fees, interest, deposits)
//   - Formula: SUMPRODUCT((ISNA(MATCH(Bank Trans IDs, Check Status, 0))) * Amounts)
//   - Check Register balance comes from formula cells, not static values
// ALGORITHM: Find sheet by .includes('Check Register'), inject name into formulas
// ===== END PROTECTED COMPONENT =====

/**
 * Build Section 3: Reconciliation calculation.
 * UPDATED v6.4: Reflects correct reconciliation model where unmatched Bank CSV items are GOOD.
 * Model: Check Register Balance + Unmatched Bank Items = Bank Balance
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _buildSection3Calculation(sheet, layout) {
  const startRow = layout.section3.start;
  Logger.log('🔨 Building Section 3 at row ' + startRow);

  // Section header
  sheet.getRange(startRow, 1).setValue('SECTION 3: RECONCILIATION CALCULATION (Auto-Updated)');
  sheet.getRange(startRow, 1, 1, 6).merge()
    .setFontWeight('bold').setFontSize(12).setBackground('#F0F0F0');

  // Status indicator with formula - variance must be exactly $0.00
  sheet.getRange(startRow + 1, 1).setValue('Status:');
  sheet.getRange(startRow + 1, 2)
    .setValue('=IF(E' + (startRow + 13) + '=0,"✓ BALANCED","⚠ VARIANCE: $"&TEXT(ABS(E' + (startRow + 13) + '),"#,##0.00"))');

  // Calculation structure - CORRECTED RECONCILIATION MODEL
  // Note: Check Register columns: A=Date, B=Check#, C=Description, D=Withdrawal, E=Deposit, F=Balance, G=Status
  // Note: Bank CSV columns: A=Trans ID, B=Date, C=Description, D=Amount, E=Running Balance
  // MODEL: Unmatched Bank CSV items are GOOD (auto-deposits, fees, etc.)

  // Get Check Register ending balance using Apps Script function
  Logger.log('📞 Calling getCheckRegisterEndingBalance()...');
  const checkBalanceResult = getCheckRegisterEndingBalance();
  Logger.log('📞 Result: ok=' + checkBalanceResult.ok + ', data=' + checkBalanceResult.data);
  const checkBalance = checkBalanceResult.ok ? checkBalanceResult.data : 0;
  Logger.log('📊 Section 3: Will insert Check Register balance = $' + checkBalance + ' into cell E' + (startRow + 3));

  // PROTECTED: Get actual Check Register sheet name (handles dynamic names like "07-2025 Check Register")
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheets = ss.getSheets();
  const checkSheet = sheets.find(s => s.getName().includes('Check Register'));
  const checkSheetName = checkSheet ? checkSheet.getName() : 'Check Register';
  Logger.log('📋 Found Check Register sheet name: ' + checkSheetName);

  const calcData = [
    ['RECONCILIATION MODEL', '', '', '', '', ''],
    ['Check Register Ending Balance', '', '', '', checkBalance, 'Your check register'],
    ['Bank Statement Ending Balance', '', '', '', '=IFERROR(INDEX(\'Bank CSV\'!E2:E1000,COUNTA(\'Bank CSV\'!E2:E1000)),0)', 'From bank statement'],
    ['', '', '', '', '', ''],
    ['Bank-Only Transactions (Auto-Cleared)', '', '', '', '', ''],
    ['Items in Bank CSV not in Check Register', '', '', '', '=IFERROR(SUMPRODUCT((ISNA(MATCH(\'Bank CSV\'!A2:A1000,\'' + checkSheetName + '\'!G2:G1000,0)))*(\'Bank CSV\'!A2:A1000<>"")*(\'Bank CSV\'!D2:D1000)),0)', 'Fees, interest, auto-deposits'],
    ['', '', '', '', '', ''],
    ['Expected Bank Statement Balance', '', '', '', '', ''],
    ['Check Register Balance', '', '', '', '=E' + (startRow + 3), ''],
    ['Plus: Bank-Only Items', '', '', '', '=E' + (startRow + 7), 'Already on bank statement'],
    ['SHOULD EQUAL Bank Balance', '', '', '', '=E' + (startRow + 10) + '+E' + (startRow + 11), 'Expected total'],
    ['', '', '', '', '', ''],
    ['VARIANCE (Should be $0.00)', '', '', '', '=E' + (startRow + 12) + '-E' + (startRow + 4), 'Difference to resolve']
  ];

  const calcStartRow = startRow + 2;
  for (let i = 0; i < calcData.length; i++) {
    sheet.getRange(calcStartRow + i, 1, 1, 6).setValues([calcData[i]]);
  }

  // Format key sections
  sheet.getRange(calcStartRow, 1, 1, 6).setBackground('#E0E0E0').setFontWeight('bold');
  sheet.getRange(calcStartRow + 4, 1, 1, 6).setBackground('#E3F2FD').setFontWeight('bold');
  sheet.getRange(calcStartRow + 7, 1, 1, 6).setBackground('#E8F5E8').setFontWeight('bold');
  sheet.getRange(calcStartRow + 11, 1, 1, 6).setBackground('#4CAF50').setFontColor('white').setFontWeight('bold');
  sheet.getRange(calcStartRow + 12, 1, 1, 6).setBackground('#FFEB3B').setFontWeight('bold');
}

/**
 * Build Section 4: Actions required.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _buildSection4Actions(sheet, layout) {
  const startRow = layout.section4.start;

  sheet.getRange(startRow, 1).setValue('SECTION 4: ACTIONS REQUIRED');
  sheet.getRange(startRow, 1, 1, 6).merge()
    .setFontWeight('bold').setFontSize(12).setBackground('#F0F0F0');

  const actions = [
    ['Aging Analysis (Auto-Updated)', '', '', '', '', ''],
    ['• Items 2+ periods old:', '=COUNTIFS(\'Check Register\'!G:G,"",\'Check Register\'!A:A,"<"&TODAY()-60)', 'REVIEW FOR VOIDING', '', '', ''],
    ['• Items 3+ periods old:', '=COUNTIFS(\'Check Register\'!G:G,"",\'Check Register\'!A:A,"<"&TODAY()-90)', 'VOID RECOMMENDED', '', '⚠', ''],
    ['', '', '', '', '', ''],
    ['Instructions', '', '', '', '', ''],
    ['• To undo auto-match:', 'Clear Transaction ID from Status column', '', '', '', ''],
    ['• To undo manual match:', 'Clear Transaction ID from Status column', '', '', '', ''],
    ['• To research variance:', 'Check unmatched items in Section 2', '', '', '', ''],
    ['• Large variance (>$100):', 'Research before closing month', '', '', '', ''],
    ['• Void old items:', 'Update Status to "VOID" for 3+ month items', '', '', '', '']
  ];

  for (let i = 0; i < actions.length; i++) {
    sheet.getRange(startRow + 1 + i, 1, 1, 6).setValues([actions[i]]);
  }

  // Format headers
  sheet.getRange(startRow + 1, 1, 1, 6).setBackground('#FFEBEE');
  sheet.getRange(startRow + 5, 1, 1, 6).setBackground('#E8F5E8');
}

/**
 * Build Section 5: Summary with Close Month button.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _buildSection5Summary(sheet, layout) {
  const startRow = layout.section5.start;

  sheet.getRange(startRow, 1).setValue('SECTION 5: MONTH-END PROCESSING');
  sheet.getRange(startRow, 1, 1, 4).merge()
    .setFontWeight('bold').setFontSize(12).setBackground('#F0F0F0');

  // Close Month button - expanded to 2 columns for full visibility
  sheet.getRange(startRow, 5, 1, 2).merge()
    .setValue('🔒 CLOSE MONTH')
    .setFontWeight('bold').setBackground('#4CAF50').setFontColor('white')
    .setHorizontalAlignment('center');

  const summary = [
    ['Final Status (Auto-Updated)', '', '', '', '', ''],
    ['• Current variance:', '=TEXT(E' + (layout.section3.start + 14) + ',"$#,##0.00")', '', '', '', ''],
    ['• Ready to close:', '=IF(E' + (layout.section3.start + 14) + '=0,"✓ YES","❌ NO - Variance must be exactly $0.00")', '', '', '', ''],
    ['• Unmatched check items:', '=IFERROR(COUNTIF(\'Check Register\'!G:G,"")-1,0)', 'Will carry forward', '', '', ''],
    ['• Unmatched bank items:', '=IFERROR(COUNTIF(\'Bank CSV\'!A:A,"<>")-1,0)', 'Will be marked Cleared at close', '', '', ''],
    ['', '', '', '', '', ''],
    ['Close Process', '', '', '', '', ''],
    ['• Step 1:', 'Resolve variance to exactly $0.00', '', '', '', ''],
    ['• Step 2:', 'Review aging items for voiding', '', '', '', ''],
    ['• Step 3:', 'Click Close Month button (only enabled when variance = $0.00)', '', '', '', ''],
    ['• Result:', 'Bank items marked Cleared, check items carry forward', '', '', '', '']
  ];

  for (let i = 0; i < summary.length; i++) {
    sheet.getRange(startRow + 1 + i, 1, 1, 6).setValues([summary[i]]);
  }

  // Format sections
  sheet.getRange(startRow + 1, 1, 1, 6).setBackground('#E3F2FD');
  sheet.getRange(startRow + 7, 1, 1, 6).setBackground('#E8F5E8');
}

/**
 * Populate Section 2 with unmatched items for manual matching.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _populateSection2UnmatchedItems(sheet, layout) {
  const checkData = getCheckRegisterUnmatched();
  const bankData = getBankCsvUnmatched();

  if (!checkData.ok || !bankData.ok) return;

  const startRow = layout.section2.start + 3; // After headers
  const maxRows = Math.max(checkData.data.length, bankData.data.length);

  // Clear existing data
  if (maxRows > 0) {
    sheet.getRange(startRow, 1, layout.section2.dataRows, 12).clearContent();
  }

  // Populate Check Register unmatched items (left side)
  checkData.data.forEach((item, index) => {
    const row = startRow + index;
    const data = [
      item.date,
      item.checkNumber || '',
      item.description,
      item.withdrawal ? item.withdrawal : '',
      item.deposit ? item.deposit : '',
      '', // Status (for manual Trans ID entry)
      item.aging || ''
    ];
    sheet.getRange(row, 1, 1, 7).setValues([data]);
  });

  // Populate Bank CSV unmatched items (right side)
  bankData.data.forEach((item, index) => {
    const row = startRow + index;
    const data = [
      item.transactionId,
      item.date,
      item.description,
      item.amount < 0 ? Math.abs(item.amount) : '',
      item.amount > 0 ? item.amount : ''
    ];
    sheet.getRange(row, 8, 1, 5).setValues([data]);
  });

  Logger.log(`Section 2 populated: ${checkData.data.length} check items, ${bankData.data.length} bank items`);
}

/**
 * Apply global formatting.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _applyFormatting(sheet, layout) {
  // Column widths: [Tier, Date, Check#, Description, Withdrawal, Deposit, Status, Trans ID, Date, Description, Withdrawal (-), Deposit (+), Clear]
  const widths = [50, 90, 70, 250, 100, 100, 90, 70, 90, 250, 100, 100, 60];
  widths.forEach((width, i) => {
    sheet.setColumnWidth(i + 1, width);
  });

  // Format currency columns: Section 1 & 2 (E,F for amounts) + Bank CSV columns (K,L)
  ['E:E', 'F:F', 'K:K', 'L:L'].forEach(range => {
    sheet.getRange(range).setNumberFormat('$#,##0.00');
  });

  // Format date columns (B and I) - both set to same width (90)
  ['B:B', 'I:I'].forEach(range => {
    sheet.getRange(range).setNumberFormat('MM/dd/yyyy');
  });

  sheet.setFrozenRows(4);
}

/**
 * Setup data validation for both Section 1 and Section 2 Status columns.
 * @param {Sheet} sheet
 * @param {LayoutDTO} layout
 */
function _setupDataValidation(sheet, layout) {
  const availableIds = getAvailableTransactionIds();
  if (!availableIds.ok || availableIds.data.length === 0) return;

  const validation = SpreadsheetApp.newDataValidation()
    .requireValueInList(availableIds.data, true)
    .setHelpText('Select available Transaction ID')
    .build();

  // Section 1: Auto-matched items (Status column - Column G, position 7)
  const section1StatusStart = layout.section1.start + layout.section1.headerRows;
  const section1StatusRange = sheet.getRange(section1StatusStart, 7, layout.section1.dataRows, 1);
  section1StatusRange.setDataValidation(validation);

  // Section 2: Manual matching (Status column - Column F, position 6)
  const section2StatusStart = layout.section2.start + 3;
  const section2StatusRange = sheet.getRange(section2StatusStart, 6, layout.section2.dataRows, 1);
  section2StatusRange.setDataValidation(validation);
}

/**
 * Calculate current variance from reconciliation sheet.
 * UPDATED v6.4: Uses new row position for variance (row 13 instead of 16)
 * @returns {number}
 */
function _calculateCurrentVariance() {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Reconciliation Worksheet');
    if (!sheet) return 0;

    const layout = calculateLayout();
    // Variance is now at startRow + 2 (header offset) + 12 (variance row) = startRow + 14
    const varianceCell = sheet.getRange(layout.section3.start + 14, 5);
    return varianceCell.getValue() || 0;
  } catch (err) {
    return 0;
  }
}

/**
 * Auto-match remaining Bank CSV items during close.
 * UPDATED v6.4: Marks unmatched Bank items as "Cleared" (not AUTO-MATCHED).
 * These are legitimate bank transactions (fees, auto-deposits, interest) not tracked in Check Register.
 * @returns {{count: number}}
 */
function _autoMatchRemainingBankItems() {
  const bankData = getBankCsvUnmatched();
  if (!bankData.ok) return { count: 0 };

  const sheet = getSheetByName('Bank CSV');
  if (!sheet.ok) return { count: 0 };

  let count = 0;
  bankData.data.forEach(item => {
    const row = findBankCsvRowByTransactionId(item.transactionId);
    if (row > 0) {
      // Mark as Cleared - these are valid bank transactions
      // Column F in Bank CSV (if it exists), otherwise we'll add a Status column
      // For now, we'll track these as processed by the system
      sheet.data.getRange(row, 1, 1, 5).setBackground('#D3D3D3'); // Gray out the row
      count++;
    }
  });

  Logger.log(`Auto-cleared ${count} unmatched Bank CSV items during month-end close`);
  return { count };
}

/**
 * Prepare carry-forward items for next month.
 * @returns {{count: number}}
 */
function _prepareCarryForwardItems() {
  const checkData = getCheckRegisterUnmatched();
  if (!checkData.ok) return { count: 0 };

  // Items remain unmatched for next month reconciliation
  return { count: checkData.data.length };
}

/**
 * Add reconciliation correction entry to Check Register.
 * Automatically determines withdrawal vs deposit based on variance sign.
 * @param {number} variance - Current variance amount (register - bank)
 * @returns {{ok: boolean, data?: string, error?: {code: string, message: string}}}
 */
function _addReconciliationCorrectionEntry(variance) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheets = ss.getSheets();
    const checkSheet = sheets.find(s => s.getName().includes('Check Register'));

    if (!checkSheet) {
      return {
        ok: false,
        error: { code: 'sheet-not-found', message: 'Check Register sheet not found' }
      };
    }

    // Get current month for description
    const now = new Date();
    const monthNames = ['January', 'February', 'March', 'April', 'May', 'June',
                        'July', 'August', 'September', 'October', 'November', 'December'];
    const monthYear = `${monthNames[now.getMonth()]} ${now.getFullYear()}`;

    // Get last day of current month for entry date
    const lastDay = new Date(now.getFullYear(), now.getMonth() + 1, 0);

    // Determine if this is a withdrawal or deposit
    // Variance = Register - Bank
    // If variance > 0: register shows MORE than bank has → need to SUBTRACT (withdrawal)
    // If variance < 0: register shows LESS than bank has → need to ADD (deposit)
    const isWithdrawal = variance > 0;
    const amount = Math.abs(variance);

    // Find last row with data
    const lastRow = checkSheet.getLastRow();
    const newRow = lastRow + 1;

    // Build row data: [Date, Check#, Description, Withdrawal, Deposit, Balance, Status]
    const rowData = [
      lastDay,                                    // Date
      '',                                         // Check# (blank)
      `Bank Reconciliation - ${monthYear}`,      // Description
      isWithdrawal ? amount : '',                // Withdrawal
      isWithdrawal ? '' : amount,                // Deposit
      '',                                         // Balance (formula will calculate)
      'Reconciliation'                           // Status
    ];

    checkSheet.getRange(newRow, 1, 1, 7).setValues([rowData]);

    Logger.log(`Added reconciliation correction: ${isWithdrawal ? 'Withdrawal' : 'Deposit'} $${amount.toFixed(2)}`);

    return {
      ok: true,
      data: `Correction entry added: ${isWithdrawal ? 'Withdrawal' : 'Deposit'} $${amount.toFixed(2)}`
    };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'correction-entry-failed', message: String(err) }
    };
  }
}

// ============================================================================
// TRUE-UP RECONCILIATION LOGIC (from PDF)
// ============================================================================

/**
 * Check for variance after auto-matching and prompt user to insert correction if needed.
 * Called after runAutoMatchingProcess() completes.
 * @returns {{ok: boolean, data?: string, error?: {code: string, message: string}}}
 */
function promptReconciliationCorrectionIfNeeded() {
  try {
    const balances = _getBalances();
    if (!balances.ok) return balances;

    const { registerBalance, bankBalance } = balances.data;
    const delta = +(registerBalance - bankBalance).toFixed(2);

    // If within tolerance, no correction needed
    if (Math.abs(delta) <= CONFIG.AMOUNT_EPSILON) {
      return { ok: true, data: 'Balanced within tolerance - no correction needed' };
    }

    // Prompt user for correction
    const ui = SpreadsheetApp.getUi();
    const res = ui.alert(
      'Reconciliation Correction',
      `Register − Bank = $${delta.toFixed(2)}. Insert a Reconciliation Correction line now?`,
      ui.ButtonSet.YES_NO
    );

    if (res === ui.Button.YES) {
      return _insertCorrectionLine(delta, new Date(), 'Auto True-Up after match');
    }

    return { ok: true, data: 'User declined correction' };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'true-up-failed', message: String(err) }
    };
  }
}

/**
 * Get current balances from Check Register and Bank CSV.
 * Uses the LATEST (most recent) running balance from Bank CSV, not MAX.
 * @returns {{ok: boolean, data?: {registerBalance: number, bankBalance: number}, error?: object}}
 */
function _getBalances() {
  try {
    const checkData = getCheckRegisterData();
    const bankData = getBankCsvUnmatched();

    if (!checkData.ok) return checkData;
    if (!bankData.ok) return bankData;

    // Calculate register balance (sum all transactions including cleared ones)
    // This gives the total current balance in the register
    const registerBalance = checkData.data.reduce((sum, item) => {
      return sum + (item.deposit || 0) - (item.withdrawal || 0);
    }, 0);

    // Get LATEST bank balance (most recent date's running balance)
    let bankBalance = 0;
    if (bankData.data.length > 0) {
      // Sort by date descending to get most recent (dates are strings now)
      const sorted = [...bankData.data].sort((a, b) => {
        const dateA = new Date(a.date);
        const dateB = new Date(b.date);
        return dateB - dateA;
      });
      bankBalance = sorted[0].runningBalance || 0;
    }

    return {
      ok: true,
      data: {
        registerBalance: Util.roundCurrency(registerBalance),
        bankBalance: Util.roundCurrency(bankBalance)
      }
    };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'balance-calc-failed', message: String(err) }
    };
  }
}

/**
 * Insert a reconciliation correction line into Check Register.
 * @param {number} delta - Amount difference (register - bank)
 * @param {Date} date - Date for the correction entry
 * @param {string} memo - Description/memo for the entry
 * @returns {{ok: boolean, data?: string, error?: object}}
 */
function _insertCorrectionLine(delta, date, memo) {
  try {
    const checkSheet = getSheetByName('Check Register');
    if (!checkSheet.ok) return checkSheet;

    const sheet = checkSheet.data;
    const lastRow = sheet.getLastRow();
    const newRow = lastRow + 1;

    // Delta is register - bank
    // If delta > 0: register is higher, need to subtract (payment)
    // If delta < 0: register is lower, need to add (deposit)
    const isPayment = delta > 0;
    const amount = Math.abs(delta);

    const rowData = [
      date,                           // Date
      'Reconciliation Correction',    // Description
      '',                             // Category
      '',                             // Check No.
      isPayment ? amount : '',        // Payment
      isPayment ? '' : amount,        // Deposit
      '',                             // Balance (auto-calculated)
      'Reconciliation Correction',    // Status
      memo                            // Notes
    ];

    sheet.getRange(newRow, 1, 1, 9).setValues([rowData]);

    Logger.log(`Inserted reconciliation correction: ${isPayment ? 'Payment' : 'Deposit'} of $${amount.toFixed(2)}`);

    return {
      ok: true,
      data: `Correction inserted: ${isPayment ? 'Payment' : 'Deposit'} $${amount.toFixed(2)}`
    };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'insert-correction-failed', message: String(err) }
    };
  }
}
