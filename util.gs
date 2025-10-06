/**
 * Module: util.gs (MERGED: Section 1 + Section 2)
 * Purpose: Parsing, normalization, and utility functions for both CSV import and reconciliation.
 * Public API (namespace Util):
 *   SECTION 1 (CSV Import):
 *   - splitLines_(text) -> string[]
 *   - parseCsvLine_(raw) -> string[]
 *   - csvCell_(line, colIndex) -> string
 *   - toDate_(s) -> Date|null
 *   - toNumber_(s) -> number
 *   - toIsoDateKey_(d) -> string
 *   - cleanDescription_(s) -> string
 *   - roundCurrency(amt) -> number
 *
 *   SECTION 2 (Reconciliation):
 *   - jaroWinklerSimilarity(s1, s2) -> number
 *   - formatCurrency(amount) -> string
 *   - formatDate(date) -> string
 *   - validateNumber(value) -> number
 * Dependencies: none
 * Notes: Implements normalization per attached "Expected CSV File Format".
 */

var Util = (function () {
  // ==========================================================================
  // SECTION 1: CSV IMPORT UTILITIES
  // ==========================================================================

  /**
   * Split text into lines, preserving non-empty trailing lines.
   * @param {string} text
   * @returns {string[]}
   */
  function splitLines_(text) {
    return String(text).replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
  }

  /**
   * Parse a CSV line into fields. Handles simple quoted fields and commas.
   * Additionally applies line-level normalization per spec.
   * @param {string} raw
   * @returns {string[]}
   */
  function parseCsvLine_(raw) {
    const line = String(raw).replace(/(^"|"$)/g, '').trim(); // spec normalization
    const out = [];
    let cur = '', inQ = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"' ) {
        if (inQ && line[i+1] === '"') { cur += '"'; i++; }
        else inQ = !inQ;
      } else if (ch === ',' && !inQ) {
        out.push(cur); cur = '';
      } else {
        cur += ch;
      }
    }
    out.push(cur);
    return out;
  }

  /**
   * Return the nth CSV cell from a raw CSV line.
   * @param {string} line
   * @param {number} colIndex zero-based
   * @returns {string}
   */
  function csvCell_(line, colIndex) {
    const cols = parseCsvLine_(line);
    return cols[colIndex] || '';
  }

  /**
   * Normalize and parse date: MM/DD/YYYY or MM-DD-YYYY
   * @param {string} s
   * @returns {Date|null}
   */
  function toDate_(s) {
    s = (s || '').replace(/"/g, '').trim();
    const m = s.match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})$/);
    if (!m) return null;
    const mm = +m[1], dd = +m[2], yyyy = +m[3];
    const d = new Date(yyyy, mm - 1, dd);
    if (d.getFullYear() !== yyyy || d.getMonth() !== mm - 1 || d.getDate() !== dd) return null;
    return d;
  }

  /**
   * Round currency to prevent floating-point drift.
   * Converts to integer cents and back for penny-accurate precision.
   * @param {number} amt
   * @returns {number}
   */
  function roundCurrency(amt) {
    return Math.round(amt * 100) / 100;
  }

  /**
   * Normalize numbers/currency.
   * @param {string|number} s
   * @returns {number}
   */
  function toNumber_(s) {
    if (typeof s === 'number') return roundCurrency(s);
    s = String(s).replace(/[,"]/g, '').trim();
    s = s.replace(/^\$/,'');
    const n = Number(s);
    return isFinite(n) ? roundCurrency(n) : NaN;
  }

  /**
   * Create YYYY-MM-DD for de-dupe keys.
   * @param {Date|any} d
   * @returns {string}
   */
  function toIsoDateKey_(d) {
    if (!(d instanceof Date)) return '';
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  /**
   * Clean and format transaction descriptions by removing bank metadata codes.
   * @param {string} rawDesc
   * @returns {string}
   */
  function cleanDescription_(rawDesc) {
    if (!rawDesc || typeof rawDesc !== 'string') return '';

    return String(rawDesc)
      // Remove common bank transaction codes
      .replace(/\s+DES:[^\s]+/g, '') // Remove DES: codes
      .replace(/\s+ID:[^\s]+/g, '')  // Remove ID: codes
      .replace(/\s+INDN:[^\s]+/g, '') // Remove INDN: codes
      .replace(/\s+CO\s+ID:[^\s]+/g, '') // Remove CO ID: codes
      .replace(/\s+CCD$/g, '') // Remove trailing CCD
      .replace(/\s+PPD$/g, '') // Remove trailing PPD
      .replace(/\s+WEB$/g, '') // Remove trailing WEB
      // Clean up merchant names that get truncated
      .replace(/Marketp\b/g, 'Marketplace')
      .replace(/\s+/g, ' ') // Normalize whitespace
      .trim();
  }

  // ==========================================================================
  // SECTION 2: RECONCILIATION UTILITIES
  // ==========================================================================

  // ===== PROTECTED COMPONENT: JARO-WINKLER SIMILARITY ALGORITHM =====
  // STATUS: BATTLE-TESTED - DO NOT MODIFY WITHOUT EXPLICIT PERMISSION
  // PROBLEM SOLVED: Transaction descriptions never match exactly between check register and bank
  // WHY COMPLEX: Simple string comparison fails because:
  //   - Case differences ("ABC Supply" vs "ABC SUPPLY")
  //   - Abbreviations vs full names ("WALMART" vs "Wal-Mart Stores")
  //   - Extra characters ("CHECK #1234 TO ABC" vs "ABC SUPPLY")
  //   - Requires similarity threshold tuning (0.8 works best after testing)
  // ALGORITHM: Jaro distance + common prefix weighting for fuzzy string matching
  // ===== END PROTECTED COMPONENT =====

  /**
   * Calculate Jaro-Winkler similarity for description matching.
   * @param {string} s1
   * @param {string} s2
   * @returns {number} Similarity score between 0 and 1
   * @example
   *   const similarity = jaroWinklerSimilarity("ABC SUPPLY", "ABC Supply Co");
   *   if (similarity > 0.8) console.log('Good match');
   */
  function jaroWinklerSimilarity(s1, s2) {
    if (!s1 || !s2) return 0;
    if (s1 === s2) return 1;

    s1 = s1.toUpperCase().trim();
    s2 = s2.toUpperCase().trim();

    const jaro = _calculateJaro(s1, s2);
    const prefix = _commonPrefixLength(s1, s2, 4);

    return jaro + (0.1 * prefix * (1 - jaro));
  }

  /**
   * Format currency consistently.
   * @param {number} amount
   * @returns {string}
   * @example
   *   formatCurrency(1234.56) // returns "$1,234.56"
   */
  function formatCurrency(amount) {
    if (typeof amount !== 'number' || !isFinite(amount)) return '$0.00';
    return '$' + amount.toLocaleString('en-US', {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2
    });
  }

  /**
   * Format date consistently.
   * @param {Date|string} date
   * @returns {string}
   * @example
   *   formatDate(new Date()) // returns "01/15/2025"
   */
  function formatDate(date) {
    const d = new Date(date);
    if (isNaN(d.getTime())) return '';

    const month = (d.getMonth() + 1).toString().padStart(2, '0');
    const day = d.getDate().toString().padStart(2, '0');
    const year = d.getFullYear();

    return `${month}/${day}/${year}`;
  }

  /**
   * Validate numeric input.
   * @param {*} value
   * @returns {number}
   */
  function validateNumber(value) {
    const num = parseFloat(value);
    return isFinite(num) ? num : 0;
  }

  // ==========================================================================
  // PRIVATE HELPER FUNCTIONS (Jaro-Winkler Algorithm)
  // ==========================================================================

  /**
   * Calculate Jaro similarity.
   * @param {string} s1
   * @param {string} s2
   * @returns {number}
   */
  function _calculateJaro(s1, s2) {
    const len1 = s1.length;
    const len2 = s2.length;

    if (len1 === 0 && len2 === 0) return 1;
    if (len1 === 0 || len2 === 0) return 0;

    const matchWindow = Math.floor(Math.max(len1, len2) / 2) - 1;
    if (matchWindow < 0) return 0;

    const s1Matches = new Array(len1).fill(false);
    const s2Matches = new Array(len2).fill(false);
    let matches = 0;

    // Find matches
    for (let i = 0; i < len1; i++) {
      const start = Math.max(0, i - matchWindow);
      const end = Math.min(i + matchWindow + 1, len2);

      for (let j = start; j < end; j++) {
        if (s2Matches[j] || s1[i] !== s2[j]) continue;
        s1Matches[i] = true;
        s2Matches[j] = true;
        matches++;
        break;
      }
    }

    if (matches === 0) return 0;

    // Count transpositions
    let transpositions = 0;
    let k = 0;

    for (let i = 0; i < len1; i++) {
      if (!s1Matches[i]) continue;
      while (!s2Matches[k]) k++;
      if (s1[i] !== s2[k]) transpositions++;
      k++;
    }

    return (matches / len1 + matches / len2 + (matches - transpositions / 2) / matches) / 3;
  }

  /**
   * Calculate common prefix length.
   * @param {string} s1
   * @param {string} s2
   * @param {number} maxLength
   * @returns {number}
   */
  function _commonPrefixLength(s1, s2, maxLength) {
    let prefix = 0;
    const minLength = Math.min(s1.length, s2.length, maxLength);

    for (let i = 0; i < minLength; i++) {
      if (s1[i] === s2[i]) {
        prefix++;
      } else {
        break;
      }
    }

    return prefix;
  }

  // ==========================================================================
  // PUBLIC API EXPORT
  // ==========================================================================

  return {
    // Section 1: CSV Import
    splitLines_: splitLines_,
    parseCsvLine_: parseCsvLine_,
    csvCell_: csvCell_,
    toDate_: toDate_,
    roundCurrency: roundCurrency,
    toNumber_: toNumber_,
    toIsoDateKey_: toIsoDateKey_,
    cleanDescription_: cleanDescription_,

    // Section 2: Reconciliation
    jaroWinklerSimilarity: jaroWinklerSimilarity,
    formatCurrency: formatCurrency,
    formatDate: formatDate,
    validateNumber: validateNumber
  };
})();
