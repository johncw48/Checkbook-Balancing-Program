/**
 * Module: validation.gs
 * Purpose: Check Register data validation and error detection.
 * Public API:
 *   - validateCheckRegister() -> {ok, warnings?, errors?}
 * Dependencies: sheets.gs, util.gs
 * Notes: Catches common data entry errors before reconciliation.
 */

/**
 * Validate Check Register for common data entry errors.
 * Call this before running auto-match to catch problems early.
 * @returns {{ok: boolean, warnings?: string[], errors?: string[], data?: ValidationResultDTO}}
 * @example
 *   const result = validateCheckRegister();
 *   if (result.errors && result.errors.length > 0) {
 *     // Show errors to user
 *   }
 */
function validateCheckRegister() {
  try {
    const checkData = getCheckRegisterData();
    if (!checkData.ok) {
      return {
        ok: false,
        errors: ['Check Register sheet not found or cannot be read']
      };
    }

    const items = checkData.data;
    const warnings = [];
    const errors = [];

    // Validation 1: Check for empty register
    if (items.length === 0) {
      warnings.push('Check Register is empty - no transactions to reconcile');
      return { ok: true, warnings, errors, data: { itemCount: 0, issues: [] } };
    }

    const issues = [];

    // Validation 2: Check for missing dates
    items.forEach((item, index) => {
      if (!item.date || item.date === 'Invalid Date') {
        issues.push({
          row: item.row,
          severity: 'error',
          issue: 'Missing or invalid date',
          suggestion: 'Enter a valid date in MM/DD/YYYY format'
        });
        errors.push(`Row ${item.row}: Missing or invalid date`);
      }
    });

    // Validation 3: Check for rows with neither withdrawal nor deposit
    items.forEach((item, index) => {
      const hasWithdrawal = item.withdrawal && item.withdrawal !== 0;
      const hasDeposit = item.deposit && item.deposit !== 0;

      // Skip beginning balance entries
      if (item.description && item.description.toLowerCase().includes('beginning balance')) {
        return;
      }

      if (!hasWithdrawal && !hasDeposit) {
        issues.push({
          row: item.row,
          severity: 'error',
          issue: 'No amount entered (both Withdrawal and Deposit are blank/zero)',
          suggestion: 'Enter amount in either Withdrawal or Deposit column'
        });
        errors.push(`Row ${item.row}: No amount entered for "${item.description || 'Unknown'}"`);
      }
    });

    // Validation 4: Check for rows with BOTH withdrawal AND deposit
    items.forEach((item, index) => {
      const hasWithdrawal = item.withdrawal && item.withdrawal !== 0;
      const hasDeposit = item.deposit && item.deposit !== 0;

      if (hasWithdrawal && hasDeposit) {
        issues.push({
          row: item.row,
          severity: 'error',
          issue: 'Amount in BOTH Withdrawal and Deposit columns',
          suggestion: 'Use only ONE column - either Withdrawal OR Deposit'
        });
        errors.push(`Row ${item.row}: Cannot have both withdrawal ($${item.withdrawal}) and deposit ($${item.deposit})`);
      }
    });

    // Validation 5: Check for missing descriptions
    items.forEach((item, index) => {
      if (!item.description || item.description.trim() === '') {
        issues.push({
          row: item.row,
          severity: 'warning',
          issue: 'Missing description',
          suggestion: 'Add description to help with matching'
        });
        warnings.push(`Row ${item.row}: Missing description (${item.withdrawal ? 'withdrawal' : 'deposit'} of $${item.withdrawal || item.deposit})`);
      }
    });

    // Validation 6: Check for negative amounts in withdrawal/deposit columns
    items.forEach((item, index) => {
      if (item.withdrawal && item.withdrawal < 0) {
        issues.push({
          row: item.row,
          severity: 'error',
          issue: 'Negative amount in Withdrawal column',
          suggestion: 'Withdrawal amounts should be positive numbers'
        });
        errors.push(`Row ${item.row}: Withdrawal should be positive, found: $${item.withdrawal}`);
      }

      if (item.deposit && item.deposit < 0) {
        issues.push({
          row: item.row,
          severity: 'error',
          issue: 'Negative amount in Deposit column',
          suggestion: 'Deposit amounts should be positive numbers'
        });
        errors.push(`Row ${item.row}: Deposit should be positive, found: $${item.deposit}`);
      }
    });

    // Validation 7: Check for duplicate Transaction IDs in Status column
    const statusIds = {};
    items.forEach((item, index) => {
      if (item.status && item.status.toString().match(/^\d+$/)) {
        const id = item.status.toString();
        if (statusIds[id]) {
          issues.push({
            row: item.row,
            severity: 'error',
            issue: `Duplicate Transaction ID "${id}" (also used on row ${statusIds[id]})`,
            suggestion: 'Each Transaction ID can only be used once - clear duplicate'
          });
          errors.push(`Row ${item.row}: Duplicate Transaction ID "${id}" (also on row ${statusIds[id]})`);
        } else {
          statusIds[id] = item.row;
        }
      }
    });

    // Validation 8: Check for Balance formula errors
    items.forEach((item, index) => {
      // Skip if balance is not a number (might be formula error)
      if (item.balance === 0) return; // Allow zero balance
      if (!item.balance || !isFinite(item.balance)) {
        issues.push({
          row: item.row,
          severity: 'warning',
          issue: 'Balance appears to be incorrect or missing',
          suggestion: 'Check balance formula in column F'
        });
        warnings.push(`Row ${item.row}: Balance may be incorrect`);
      }
    });

    // Validation 9: Check for unreasonably large amounts (possible typos)
    items.forEach((item, index) => {
      const amount = item.withdrawal || item.deposit || 0;
      if (amount > 1000000) { // Over $1 million
        issues.push({
          row: item.row,
          severity: 'warning',
          issue: `Very large amount: $${amount.toLocaleString()}`,
          suggestion: 'Verify this amount is correct (not a typo with extra zeros)'
        });
        warnings.push(`Row ${item.row}: Unusually large amount $${amount.toLocaleString()} - verify correct`);
      }
    });

    // Validation 10: Check balance continuity (each row's balance should relate to previous)
    for (let i = 1; i < items.length; i++) {
      const prev = items[i - 1];
      const curr = items[i];

      if (!prev.balance || !curr.balance) continue;

      const expectedBalance = prev.balance + (curr.deposit || 0) - (curr.withdrawal || 0);
      const actualBalance = curr.balance;
      const diff = Math.abs(expectedBalance - actualBalance);

      // Allow 1 cent rounding difference
      if (diff > 0.01) {
        issues.push({
          row: curr.row,
          severity: 'error',
          issue: `Balance calculation error: Expected $${expectedBalance.toFixed(2)}, found $${actualBalance.toFixed(2)} (diff: $${diff.toFixed(2)})`,
          suggestion: 'Check balance formula - may have been manually edited'
        });
        errors.push(`Row ${curr.row}: Balance calculation error (expected $${expectedBalance.toFixed(2)}, got $${actualBalance.toFixed(2)})`);
      }
    }

    return {
      ok: true,
      warnings: warnings.length > 0 ? warnings : undefined,
      errors: errors.length > 0 ? errors : undefined,
      data: {
        itemCount: items.length,
        issues,
        summary: {
          totalIssues: issues.length,
          errorCount: errors.length,
          warningCount: warnings.length
        }
      }
    };

  } catch (err) {
    return {
      ok: false,
      errors: [`Validation failed: ${String(err)}`]
    };
  }
}

/**
 * Show validation results to user in a dialog.
 * @returns {{ok: boolean, data?: string}}
 */
function showCheckRegisterValidation() {
  try {
    const result = validateCheckRegister();
    const ui = SpreadsheetApp.getUi();

    if (!result.ok) {
      ui.alert('Validation Error', result.errors.join('\n'), ui.ButtonSet.OK);
      return { ok: false };
    }

    if (!result.errors && !result.warnings) {
      ui.alert(
        'Check Register Validation',
        `✓ No issues found!\n\nValidated ${result.data.itemCount} transactions.`,
        ui.ButtonSet.OK
      );
      return { ok: true, data: 'validation-passed' };
    }

    let message = `Validated ${result.data.itemCount} transactions\n\n`;

    if (result.errors && result.errors.length > 0) {
      message += `❌ ERRORS (${result.errors.length}):\n`;
      message += result.errors.slice(0, 10).join('\n'); // Show first 10
      if (result.errors.length > 10) {
        message += `\n... and ${result.errors.length - 10} more errors`;
      }
      message += '\n\n';
    }

    if (result.warnings && result.warnings.length > 0) {
      message += `⚠️ WARNINGS (${result.warnings.length}):\n`;
      message += result.warnings.slice(0, 5).join('\n'); // Show first 5
      if (result.warnings.length > 5) {
        message += `\n... and ${result.warnings.length - 5} more warnings`;
      }
    }

    message += '\n\nFix errors before running auto-match.';

    ui.alert('Check Register Validation', message, ui.ButtonSet.OK);
    return { ok: true, data: 'validation-completed' };

  } catch (err) {
    return {
      ok: false,
      error: { code: 'validation-display-failed', message: String(err) }
    };
  }
}

/**
 * Get validation results for programmatic use (e.g., in reconciliation dialog).
 * @returns {{ok: boolean, hasErrors: boolean, hasWarnings: boolean, errorCount: number, warningCount: number, messages?: string[]}}
 */
function getValidationSummary() {
  const result = validateCheckRegister();

  if (!result.ok) {
    return {
      ok: false,
      hasErrors: true,
      hasWarnings: false,
      errorCount: 1,
      warningCount: 0,
      messages: result.errors
    };
  }

  return {
    ok: true,
    hasErrors: !!(result.errors && result.errors.length > 0),
    hasWarnings: !!(result.warnings && result.warnings.length > 0),
    errorCount: result.errors ? result.errors.length : 0,
    warningCount: result.warnings ? result.warnings.length : 0,
    messages: [...(result.errors || []), ...(result.warnings || [])]
  };
}
