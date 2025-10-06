/**
 * Module: webapps.gs (MERGED: Section 1 + Section 2)
 * Purpose: Entry point, templating helpers, and spreadsheet menu integration for both systems.
 * Public API:
 *   - doGet() -> HtmlOutput
 *   - include(name) -> string
 *   - onOpen() -> void
 *
 *   SECTION 1 (CSV Import):
 *   - openImportDialog() -> {ok, data}
 *
 *   SECTION 2 (Reconciliation):
 *   - openReconciliationDialog() -> {ok, data}
 *   - buildReconciliationWorksheet() -> {ok, data}
 *   - executeAutoMatch(criteria) -> {ok, data}
 *   - processManualMatch(transactionId, checkRegisterRow) -> {ok, data}
 *   - getReconciliationStatus() -> {ok, data}
 *   - closeMonth() -> {ok, data}
 * Dependencies: checkbook.gs, reconciliation.gs, matching.gs
 * Notes: Adds viewport meta for responsive UI.
 */

/**
 * Serve the main landing UI (reconciliation system takes precedence).
 * @returns {HtmlOutput}
 */
function doGet() {
  const tpl = HtmlService.createTemplateFromFile('recon-index');
  const out = tpl.evaluate()
    .setTitle('Checkbook System - Reconciliation')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  return out;
}

/**
 * Include an HTML partial by name.
 * @param {string} name
 * @returns {string}
 */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

/**
 * Add both "Checkbook" and "Reconciliation" menus when the Spreadsheet opens.
 * @example
 *   // Triggered automatically by the container
 *   onOpen();
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();

  // Section 1: CSV Import menu
  ui.createMenu('Checkbook')
    .addItem('Import CSV', 'openImportDialog')
    .addSeparator()
    .addItem('Validate Check Register', 'showCheckRegisterValidation')
    .addToUi();

  // Section 2: Reconciliation menu
  ui.createMenu('Reconciliation')
    .addItem('Open Reconciliation System', 'openReconciliationDialog')
    .addSeparator()
    .addItem('Build Reconciliation Sheet', 'buildReconciliationWorksheet')
    .addItem('🔄 Load Status (Refresh Data)', 'onLoadStatusButtonClick')
    .addSeparator()
    .addItem('Check for True-Up Needed', 'promptReconciliationCorrectionIfNeeded')
    .addToUi();
}

// ============================================================================
// SECTION 1: CSV IMPORT FUNCTIONS
// ============================================================================

/**
 * Open the CSV import dialog.
 * @returns {{ok:boolean, data?:string}}
 * @example
 *   openImportDialog();
 */
function openImportDialog() {
  const html = HtmlService.createHtmlOutputFromFile('import')
    .setWidth(520)
    .setHeight(480);
  SpreadsheetApp.getUi().showModalDialog(html, 'Import Bank CSV');
  return { ok: true, data: 'dialog-opened' };
}

// ============================================================================
// SECTION 2: RECONCILIATION FUNCTIONS
// ============================================================================

/**
 * Open reconciliation dialog from spreadsheet menu.
 * @returns {{ok: boolean, data?: string}}
 */
function openReconciliationDialog() {
  try {
    const html = HtmlService.createHtmlOutputFromFile('recon-index')
      .setWidth(1400)
      .setHeight(900);
    SpreadsheetApp.getUi().showModalDialog(html, 'Bank Reconciliation System');
    return { ok: true, data: 'dialog-opened' };
  } catch (err) {
    Logger.log('ERROR in openReconciliationDialog: ' + err);
    SpreadsheetApp.getUi().alert('Error opening dialog: ' + err);
    return {
      ok: false,
      error: { code: 'dialog-failed', message: String(err) }
    };
  }
}

/**
 * Build reconciliation worksheet with complete structure.
 * @returns {{ok: boolean, data?: LayoutDTO, error?: {code: string, message: string}}}
 * @example
 *   const res = buildReconciliationWorksheet();
 *   if (res.ok) console.log('Built at:', res.data);
 */
function buildReconciliationWorksheet() {
  try {
    return createReconciliationSheet();
  } catch (err) {
    return {
      ok: false,
      error: { code: 'build-failed', message: String(err) }
    };
  }
}

/**
 * Execute three-tier automated matching process.
 * @param {{enableTier1?: boolean, enableTier2?: boolean, enableTier3?: boolean}} criteria
 * @returns {{ok: boolean, data?: MatchResultDTO, error?: {code: string, message: string}}}
 * @example
 *   const res = executeAutoMatch({enableTier1: true});
 */
function executeAutoMatch(criteria = {}) {
  try {
    return runAutoMatchingProcess(criteria);
  } catch (err) {
    return {
      ok: false,
      error: { code: 'match-failed', message: String(err) }
    };
  }
}

/**
 * Process manual match validation and application.
 * @param {string} transactionId
 * @param {number} checkRegisterRow
 * @returns {{ok: boolean, data?: string, error?: {code: string, message: string}}}
 */
function processManualMatch(transactionId, checkRegisterRow) {
  try {
    return validateAndApplyManualMatch(transactionId, checkRegisterRow);
  } catch (err) {
    return {
      ok: false,
      error: { code: 'manual-match-failed', message: String(err) }
    };
  }
}

/**
 * Get current reconciliation status and data.
 * @returns {{ok: boolean, data?: ReconciliationStatusDTO, error?: {code: string, message: string}}}
 */
function getReconciliationStatus() {
  try {
    return getCurrentReconciliationData();
  } catch (err) {
    return {
      ok: false,
      error: { code: 'status-failed', message: String(err) }
    };
  }
}

/**
 * Finalize month-end reconciliation process.
 * @returns {{ok: boolean, data?: CloseResultDTO, error?: {code: string, message: string}}}
 */
function closeMonth() {
  try {
    return processMonthEndClose();
  } catch (err) {
    return {
      ok: false,
      error: { code: 'close-failed', message: String(err) }
    };
  }
}

/**
 * Handle Load Status button click from worksheet.
 * Refreshes Section 2 data and shows confirmation.
 * @returns {{ok: boolean, data?: string, error?: {code: string, message: string}}}
 */
function onLoadStatusButtonClick() {
  try {
    const statusResult = getCurrentReconciliationData();
    if (!statusResult.ok) return statusResult;

    const reconSheet = getSheetByName('Reconciliation Worksheet');
    if (!reconSheet.ok) return reconSheet;

    const layout = calculateLayout();
    _populateSection2UnmatchedItems(reconSheet.data, layout);

    const ui = SpreadsheetApp.getUi();
    ui.alert(
      'Status Loaded',
      `Check Register: ${statusResult.data.summary.checkRegisterCount} unmatched items\n` +
      `Bank CSV: ${statusResult.data.summary.bankCsvCount} unmatched items\n\n` +
      `Sections 1 and 2 refreshed successfully.`,
      ui.ButtonSet.OK
    );

    return {
      ok: true,
      data: `Loaded ${statusResult.data.summary.checkRegisterCount} check items, ${statusResult.data.summary.bankCsvCount} bank items`
    };
  } catch (err) {
    return {
      ok: false,
      error: { code: 'load-status-failed', message: String(err) }
    };
  }
}
