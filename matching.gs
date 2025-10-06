/**
 * Module: matching.gs (SECTION 2: Reconciliation Matching)
 * Purpose: Three-tier automated matching + manual match validation.
 * Public API:
 *   - runAutoMatchingProcess(criteria) -> {ok, data: MatchResultDTO}
 *   - validateAndApplyManualMatch(transactionId, checkRegisterRow) -> {ok, data}
 * Dependencies: sheets.gs, util.gs, reconciliation.gs
 * Invariants: All writes use LockService; batch operations for performance.
 */

// ===== PROTECTED COMPONENT: THREE-TIER AUTO-MATCHING =====
// STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
// PROBLEM SOLVED: Bank transactions post with timing delays and description variations
// WHY COMPLEX: Real bank data has:
//   - Check dates ≠ bank posting dates (can differ by days/weeks)
//   - Description variations ("ABC SUPPLY" vs "ABC Supply Co")
//   - Processing delays requiring progressive date tolerance
//   - Must prevent duplicate matches across tiers
//   - Amount direction validation (withdrawals vs deposits vs negative amounts)
// ALGORITHM: Tier 1 (exact date) → Tier 2 (±7 days) → Tier 3 (±30 days)
// ===== END PROTECTED COMPONENT =====

/**
 * Execute three-tier auto-matching process.
 * @param {{enableTier1?: boolean, enableTier2?: boolean, enableTier3?: boolean}} criteria
 * @returns {{ok: boolean, data?: MatchResultDTO, error?: {code: string, message: string}}}
 * @example
 *   const res = runAutoMatchingProcess({enableTier1: true, enableTier2: false});
 */
function runAutoMatchingProcess(criteria = {}) {
  const lock = LockService.getDocumentLock();

  try {
    // Validate lock acquisition
    const hasLock = lock.tryLock(10000);
    if (!hasLock) {
      return {
        ok: false,
        error: { code: 'system-busy', message: 'System is busy. Please try again in a moment.' }
      };
    }

    const checkData = getCheckRegisterUnmatched();
    const bankData = getBankCsvUnmatched();

    if (!checkData.ok) return checkData;
    if (!bankData.ok) return bankData;

    // Track used items across all tiers in memory
    const usedCheckRows = new Set();
    const usedBankIds = new Set();

    const matches = {
      tier1: criteria.enableTier1 !== false ? _executeTier1Matching(checkData.data, bankData.data, usedCheckRows, usedBankIds) : [],
      tier2: criteria.enableTier2 !== false ? _executeTier2Matching(checkData.data, bankData.data, usedCheckRows, usedBankIds) : [],
      tier3: criteria.enableTier3 !== false ? _executeTier3Matching(checkData.data, bankData.data, usedCheckRows, usedBankIds) : []
    };

    _applyMatches(matches);
    Logger.log('✅ RUNNING NEW CODE v6.4 - All Fixes Applied! Used Sets to prevent duplicates.');

    // Refresh Section 2 with updated unmatched items
    _refreshSection2AfterMatching();

    return {
      ok: true,
      data: {
        matches,
        summary: {
          tier1Count: matches.tier1.length,
          tier2Count: matches.tier2.length,
          tier3Count: matches.tier3.length,
          totalMatches: matches.tier1.length + matches.tier2.length + matches.tier3.length,
          executedAt: new Date().toISOString()
        }
      }
    };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'auto-match-failed', message: String(err) }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Validate and apply manual match entry.
 * @param {string} transactionId
 * @param {number} checkRegisterRow
 * @returns {{ok: boolean, data?: string, error?: {code: string, message: string}}}
 */
function validateAndApplyManualMatch(transactionId, checkRegisterRow) {
  try {
    // Get the check register item
    const checkData = getCheckRegisterData();
    if (!checkData.ok) return checkData;

    const checkItem = checkData.data.find(item => item.row === checkRegisterRow);
    if (!checkItem) {
      return {
        ok: false,
        error: { code: 'invalid-row', message: 'Check register row not found' }
      };
    }

    // Get the bank CSV item
    const bankData = getBankCsvUnmatched();
    if (!bankData.ok) return bankData;

    const bankItem = bankData.data.find(item => item.transactionId === transactionId);
    if (!bankItem) {
      return {
        ok: false,
        error: { code: 'invalid-trans-id', message: 'Transaction ID not found or already matched' }
      };
    }

    // Validate amounts match
    if (!_isExactAmountMatch(checkItem, bankItem)) {
      return {
        ok: false,
        error: {
          code: 'amount-mismatch',
          message: `Amounts don't match. Check: $${checkItem.withdrawal || checkItem.deposit}, Bank: $${Math.abs(bankItem.amount)}`
        }
      };
    }

    // Validate amount types (withdrawal vs deposit)
    if (!_validateAmountTypes(checkItem, bankItem)) {
      return {
        ok: false,
        error: {
          code: 'type-mismatch',
          message: 'Transaction types don\'t match (withdrawal vs deposit)'
        }
      };
    }

    // Validate description similarity
    const similarity = Util.jaroWinklerSimilarity(checkItem.description, bankItem.description);
    if (similarity < 0.5) {
      return {
        ok: false,
        error: {
          code: 'description-mismatch',
          message: `Descriptions too different (${(similarity * 100).toFixed(0)}% similar). Check: "${checkItem.description}", Bank: "${bankItem.description}"`
        }
      };
    }

    // Apply the match
    const checkSheet = getSheetByName('Check Register');
    if (!checkSheet.ok) return checkSheet;

    checkSheet.data.getRange(checkRegisterRow, 7).setValue(transactionId);

    return {
      ok: true,
      data: `Matched check row ${checkRegisterRow} to transaction ${transactionId}`
    };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'manual-match-failed', message: String(err) }
    };
  }
}

// === Private Implementation ===

/**
 * Execute Tier 1 matching: exact date + amount + description similarity > 0.8.
 * @param {Array} checkItems
 * @param {Array} bankItems
 * @param {Set} usedCheckRows - Track used check items across all tiers
 * @param {Set} usedBankIds - Track used bank items across all tiers
 * @returns {Array<MatchDTO>}
 */
function _executeTier1Matching(checkItems, bankItems, usedCheckRows, usedBankIds) {
  const matches = [];

  checkItems.forEach(checkItem => {
    if (checkItem.status || usedCheckRows.has(checkItem.row)) return; // Already matched

    bankItems.forEach(bankItem => {
      if (usedBankIds.has(bankItem.transactionId)) return;

      if (_isExactDateMatch(checkItem.date, bankItem.date) &&
          _isExactAmountMatch(checkItem, bankItem) &&
          _validateAmountTypes(checkItem, bankItem) &&
          Util.jaroWinklerSimilarity(checkItem.description, bankItem.description) > 0.8) {

        matches.push({
          tier: 1,
          checkItem,
          bankItem,
          similarity: Util.jaroWinklerSimilarity(checkItem.description, bankItem.description)
        });
        usedCheckRows.add(checkItem.row);
        usedBankIds.add(bankItem.transactionId);
      }
    });
  });

  return matches;
}

/**
 * Execute Tier 2 matching: date ±7 days + amount + description similarity > 0.8.
 * @param {Array} checkItems
 * @param {Array} bankItems
 * @param {Set} usedCheckRows - Track used check items across all tiers
 * @param {Set} usedBankIds - Track used bank items across all tiers
 * @returns {Array<MatchDTO>}
 */
function _executeTier2Matching(checkItems, bankItems, usedCheckRows, usedBankIds) {
  const matches = [];

  checkItems.forEach(checkItem => {
    if (checkItem.status || usedCheckRows.has(checkItem.row)) return; // Already matched

    bankItems.forEach(bankItem => {
      if (usedBankIds.has(bankItem.transactionId)) return;

      if (_isDateWithinRange(checkItem.date, bankItem.date, 7) &&
          _isExactAmountMatch(checkItem, bankItem) &&
          _validateAmountTypes(checkItem, bankItem) &&
          Util.jaroWinklerSimilarity(checkItem.description, bankItem.description) > 0.8) {

        matches.push({
          tier: 2,
          checkItem,
          bankItem,
          similarity: Util.jaroWinklerSimilarity(checkItem.description, bankItem.description)
        });
        usedCheckRows.add(checkItem.row);
        usedBankIds.add(bankItem.transactionId);
      }
    });
  });

  return matches;
}

/**
 * Execute Tier 3 matching: date ±30 days + amount + description similarity > 0.8.
 * @param {Array} checkItems
 * @param {Array} bankItems
 * @param {Set} usedCheckRows - Track used check items across all tiers
 * @param {Set} usedBankIds - Track used bank items across all tiers
 * @returns {Array<MatchDTO>}
 */
function _executeTier3Matching(checkItems, bankItems, usedCheckRows, usedBankIds) {
  const matches = [];

  checkItems.forEach(checkItem => {
    if (checkItem.status || usedCheckRows.has(checkItem.row)) return; // Already matched

    bankItems.forEach(bankItem => {
      if (usedBankIds.has(bankItem.transactionId)) return;

      if (_isDateWithinRange(checkItem.date, bankItem.date, 30) &&
          _isExactAmountMatch(checkItem, bankItem) &&
          _validateAmountTypes(checkItem, bankItem) &&
          Util.jaroWinklerSimilarity(checkItem.description, bankItem.description) > 0.8) {

        matches.push({
          tier: 3,
          checkItem,
          bankItem,
          similarity: Util.jaroWinklerSimilarity(checkItem.description, bankItem.description)
        });
        usedCheckRows.add(checkItem.row);
        usedBankIds.add(bankItem.transactionId);
      }
    });
  });

  return matches;
}

/**
 * Apply matches to both Check Register and reconciliation sheet.
 * Batches Status column updates for performance.
 * @param {{tier1: Array, tier2: Array, tier3: Array}} matches
 */
function _applyMatches(matches) {
  const checkSheet = getSheetByName('Check Register');
  const reconSheet = getSheetByName('Reconciliation Worksheet');

  if (!checkSheet.ok || !reconSheet.ok) return;

  const layout = getCurrentLayout();

  // Collect all Status updates for batching
  const statusUpdates = [];

  // Calculate data row start (after all headers)
  const dataRowStart = layout.section1.headerRows;

  // Apply Tier 1 matches
  matches.tier1.forEach((match, index) => {
    statusUpdates.push([match.checkItem.row, match.bankItem.transactionId]);
    _addMatchToReconSheet(reconSheet.data, layout, match, index + dataRowStart);
  });

  // Apply Tier 2 matches
  matches.tier2.forEach((match, index) => {
    statusUpdates.push([match.checkItem.row, match.bankItem.transactionId]);
    _addMatchToReconSheet(reconSheet.data, layout, match, index + dataRowStart + matches.tier1.length);
  });

  // Apply Tier 3 matches
  matches.tier3.forEach((match, index) => {
    statusUpdates.push([match.checkItem.row, match.bankItem.transactionId]);
    _addMatchToReconSheet(reconSheet.data, layout, match, index + dataRowStart + matches.tier1.length + matches.tier2.length);
  });

  // Batch update all Status columns at once
  _batchUpdateCheckRegisterStatus(statusUpdates);
  Logger.log(`Batch updated ${statusUpdates.length} Status column entries`);
}

/**
 * Batch update Check Register Status column for performance.
 * @param {Array<[number, string]>} updates - Array of [row, transactionId]
 */
function _batchUpdateCheckRegisterStatus(updates) {
  if (updates.length === 0) return;

  const checkSheet = getSheetByName('Check Register');
  if (!checkSheet.ok) return;

  const sheet = checkSheet.data;

  updates.forEach(([row, transactionId]) => {
    sheet.getRange(row, 7).setValue(transactionId);
  });

  Logger.log(`Batch updated ${updates.length} check register rows`);
}

/**
 * Check if two dates match exactly.
 * @param {string} checkDate
 * @param {string} bankDate
 * @returns {boolean}
 */
function _isExactDateMatch(checkDate, bankDate) {
  return checkDate === bankDate;
}

/**
 * Check if bank date is within tolerance of check date.
 * @param {string} checkDate
 * @param {string} bankDate
 * @param {number} daysTolerance
 * @returns {boolean}
 */
function _isDateWithinRange(checkDate, bankDate, daysTolerance) {
  const check = new Date(checkDate);
  const bank = new Date(bankDate);
  const diffDays = Math.abs((bank - check) / (1000 * 60 * 60 * 24));
  return diffDays <= daysTolerance;
}

/**
 * Check if amounts match exactly (within penny).
 * @param {Object} checkItem
 * @param {Object} bankItem
 * @returns {boolean}
 */
function _isExactAmountMatch(checkItem, bankItem) {
  const checkAmount = checkItem.withdrawal || checkItem.deposit || 0;
  const bankAmount = Math.abs(bankItem.amount);
  return Math.abs(checkAmount - bankAmount) < 0.01;
}

/**
 * Validate that amount types match (withdrawal vs deposit).
 * @param {Object} checkItem
 * @param {Object} bankItem
 * @returns {boolean}
 */
function _validateAmountTypes(checkItem, bankItem) {
  const isCheckWithdrawal = checkItem.withdrawal && checkItem.withdrawal > 0;
  const isCheckDeposit = checkItem.deposit && checkItem.deposit > 0;
  const isBankWithdrawal = bankItem.amount < 0;
  const isBankDeposit = bankItem.amount > 0;

  // Both should be withdrawals or both should be deposits
  if (isCheckWithdrawal && isBankWithdrawal) return true;
  if (isCheckDeposit && isBankDeposit) return true;

  return false;
}

/**
 * Add a match to the reconciliation sheet Section 1.
 * @param {Sheet} sheet
 * @param {Object} layout
 * @param {Object} match
 * @param {number} rowIndex
 */
function _addMatchToReconSheet(sheet, layout, match, rowIndex) {
  const row = layout.section1.start + rowIndex;

  const data = [
    match.tier,
    match.checkItem.date,
    match.checkItem.checkNumber || '',
    match.checkItem.description,
    match.checkItem.withdrawal || '',
    match.checkItem.deposit || '',
    'Matched',
    match.bankItem.transactionId,
    match.bankItem.date,
    match.bankItem.description,
    match.bankItem.amount < 0 ? Math.abs(match.bankItem.amount) : '',
    match.bankItem.amount > 0 ? match.bankItem.amount : '',
    'Clear'
  ];

  sheet.getRange(row, 1, 1, 13).setValues([data]);

  // Color code by tier
  const bgColor = match.tier === 1 ? '#E8F5E8' : '#E3F2FD';
  sheet.getRange(row, 1, 1, 13).setBackground(bgColor);
}

/**
 * Get current layout from reconciliation sheet.
 * Depends on calculateLayout() from reconciliation.gs (global scope).
 * @returns {Object}
 */
function getCurrentLayout() {
  return calculateLayout(); // Defined in reconciliation.gs
}

/**
 * Refresh Section 2 with updated unmatched items after matching.
 * Calls function from reconciliation.gs in global scope.
 */
function _refreshSection2AfterMatching() {
  const reconSheet = getSheetByName('Reconciliation Worksheet');
  if (!reconSheet.ok) return;

  const layout = calculateLayout();
  _populateSection2UnmatchedItems(reconSheet.data, layout); // Defined in reconciliation.gs
  Logger.log('Section 2 refreshed after matching');
}
