/* expenses.gs */

/**
 * Sums amounts located immediately to the left of
 * matching expense descriptions.
 *
 * Search terms are comma-separated and case-insensitive.
 * All inclusion terms must match.
 * Any exclusion term prevents a match.
 * Prefix the inclusion text with ~ to return a label.
 *
 * @param {Array<Array<*>>} range Expense data.
 * @param {string} textContains Required search terms.
 * @param {string} textDoesNotContain Excluded search terms.
 * @return {number|string} Rounded expense total.
 * @customfunction
 */
function iSpent(range, textContains, textDoesNotContain = '') {
  if (typeof textContains !== 'string') {
    throw new Error('Search text must be a string.');
  }

  const includeLabel = textContains.startsWith('~');
  const label = includeLabel
    ? textContains.substring(1)
    : textContains;

  const includedTerms = parseSearchTerms(label);
  const excludedTerms = parseSearchTerms(textDoesNotContain);

  if (includedTerms.length === 0) {
    throw new Error('At least one search term is required.');
  }

  const rows = Array.isArray(range) ? range : [[range]];
  let total = 0;

  visitExpensePairs_(rows, (amount, description) => {
    if (matchesExpense(description, includedTerms, excludedTerms)) {
      total += amount;
    }
  });

  const roundedTotal = Math.round(total);

  return includeLabel
    ? `${label}: ${roundedTotal}`
    : roundedTotal;
}

/**
 * @deprecated Use spendingSummary instead.
 *
 * @param {string} range Range in A1 notation.
 * @param {string} textContains Required phrase.
 * @param {string} [textDoesNotContain] Excluded phrase.
 * @return {string} Expense summary.
 * @customfunction
 */
function slowSpent(range, textContains, textDoesNotContain) {
  return spendingSummary(range, textContains, textDoesNotContain);
}

/**
 * @deprecated Use spendingSummary instead.
 * @customfunction
 */
function sumIfRightColumnContains(rangeAddress, text, textDoesNotContain) {
  return spendingSummary(rangeAddress, text, textDoesNotContain);
}

/**
 * Calculates actual and planned expenses.
 *
 * Bold amounts represent actual expenses.
 * Non-bold amounts represent planned expenses.
 *
 * @param {string} rangeAddress Range in A1 notation.
 * @param {string} text Required search text.
 * @param {string} [textDoesNotContain] Excluded search text.
 * @return {string} Expense summary.
 * @customfunction
 */
function spendingSummary(rangeAddress, text, textDoesNotContain = '') {
  const sheet = SpreadsheetApp.getActiveSheet();
  const range = sheet.getRange(rangeAddress);

  const firstColumn = range.getColumn();
  const hasExternalLeftColumn = firstColumn > 1;

  // Include the adjacent left column when it exists.
  const dataRange = sheet.getRange(
    range.getRow(),
    hasExternalLeftColumn ? firstColumn - 1 : firstColumn,
    range.getNumRows(),
    range.getNumColumns() + (hasExternalLeftColumn ? 1 : 0)
  );

  const values = dataRange.getValues();
  const fontWeights = dataRange.getFontWeights();

  // Preserve the original single-phrase matching behaviour.
  const includedTerms = [String(text).toLowerCase()];
  const excludedTerms = textDoesNotContain
    ? [String(textDoesNotContain).toLowerCase()]
    : [];

  let sumSpent = 0;
  let sumPlanned = 0;

  visitExpensePairs_(values, (amount, description, row, col) => {
    if (!matchesExpense(description, includedTerms, excludedTerms)) {
      return;
    }

    if (fontWeights[row][col] === 'bold') {
      sumSpent += amount;
    } else {
      sumPlanned += amount;
    }
  });

  let result = `You spent ${sumSpent} on ${text}`;

  if (textDoesNotContain) {
    result += ` (minus ${String(textDoesNotContain).toLowerCase()})`;
  }

  if (sumPlanned > 0) {
    result += ` and plan ${sumPlanned} more.`;
  }

  return result;
}


// ==================================================
// EXPENSE MATCHING HELPERS
// ==================================================

/**
 * Converts comma-separated search text into normalized terms.
 *
 * @param {string} [text] Search input.
 * @return {string[]} Lowercase terms.
 */
function parseSearchTerms(text = '') {
  return String(text ?? '')
    .toLowerCase()
    .split(',')
    .map(term => term.trim())
    .filter(term => term !== '');
}

/**
 * Checks whether a description matches the expense criteria.
 *
 * @param {*} description Candidate description.
 * @param {string[]} includedTerms Required lowercase terms.
 * @param {string[]} [excludedTerms] Disallowed lowercase terms.
 * @return {boolean} Whether the description matches.
 */
function matchesExpense(description, includedTerms, excludedTerms = []) {
  if (typeof description !== 'string' || isNumber(description)) {
    return false;
  }

  const text = description.toLowerCase();

  return containsAll(text, includedTerms) &&
         !containsAny(text, excludedTerms);
}

/**
 * Visits numeric amounts with adjacent text, including numeric strings.
 * Each caller decides which descriptions qualify for its search.
 *
 * @param {Array<Array<*>>} values Sheet values in row order.
 * @param {Function} visitor Receives amount, description and the zero-based
 *     row and column of the amount.
 */
function visitExpensePairs_(values, visitor) {
  values.forEach((row, rowIndex) => {
    for (let col = 0; col + 1 < row.length; col++) {
      const description = row[col + 1];
      if (typeof description === 'string' && isNumber(row[col])) {
        visitor(Number(row[col]), description, rowIndex, col);
      }
    }
  });
}
