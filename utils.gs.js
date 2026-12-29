/* utils.gs */

// ==================================================
// GENERAL UTILITIES
// ==================================================

/**
 * Returns the constructor name of a value.
 *
 * @param {*} value Input value.
 * @return {string} Constructor name or an empty string.
 */
function getTypeName(value) {
  return value?.constructor?.name ?? '';
}

/**
 * Checks whether a value is a finite number or a numeric string.
 *
 * @param {*} value Candidate amount.
 * @return {boolean} Whether the value is numeric.
 */
function isNumber(value) {
  if (typeof value === 'string' && value.trim() !== '') {
    return Number.isFinite(Number(value));
  }

  return Number.isFinite(value);
}

// ==================================================
// STRING UTILITIES
// ==================================================

/**
 * Checks whether text contains at least one of the given words.
 * Matching is case-sensitive.
 *
 * @param {string} text Text to search.
 * @param {string[]} words Substrings to find.
 * @return {boolean} Whether the search succeeds.
 */
function containsAny(text, words) {
  if (!text || !Array.isArray(words)) {
    return false;
  }

  return words.some(word => text.includes(word));
}

/**
 * Checks whether text contains all the given words.
 * Matching is case-sensitive.
 *
 * @param {string} text Text to search.
 * @param {string[]} words Substrings to find.
 * @return {boolean} Whether the search succeeds.
 */
function containsAll(text, words) {
  if (!text || !Array.isArray(words) || words.length === 0) {
    return false;
  }

  return words.every(word => text.includes(word));
}

/**
 * Replaces numbered placeholders with the supplied values.
 * Placeholders without corresponding values remain unchanged.
 *
 * Example: formatString('Hello {0}', 'John')
 *
 * @param {string} template Text with numbered placeholders.
 * @param {...*} args Replacement values.
 * @return {string} Formatted text.
 */
function formatString(template, ...args) {
  return template.replace(/\{(\d+)\}/g, (match, index) =>
    args[index] !== undefined ? args[index] : match
  );
}

// ==================================================
// SPREADSHEET UTILITIES
// ==================================================

/**
 * Returns the name of the current spreadsheet sheet.
 *
 * @return {string} Sheet name.
 * @customfunction
 */
function SHEETNAME() {
  return SpreadsheetApp.getActiveSheet().getName();
}

/**
 * Executes a callback for each cell in the active range.
 *
 * @param {Function} visitor Callback receiving a single-cell range.
 */
function visitActiveSelection(visitor) {
  const range = SpreadsheetApp.getActiveRange();

  if (!range) {
    return;
  }

  const rows = range.getNumRows();
  const cols = range.getNumColumns();

  for (let row = 1; row <= rows; row++) {
    for (let col = 1; col <= cols; col++) {
      visitor(range.getCell(row, col));
    }
  }
}

/**
 * Keeps literal strings beginning with an equals sign out of formula parsing.
 *
 * @param {string} text Cell text.
 * @return {string} Value ready for a spreadsheet write.
 */
function asCellText_(text) {
  return text.startsWith('=') ? "'" + text : text;
}

/**
 * Writes a plain selection in one batch. In mixed selections, writes only
 * contiguous runs of non-formula cells so formulas are never rewritten.
 *
 * @param {GoogleAppsScript.Spreadsheet.Range} range Selected cells.
 * @param {string} text Suffix to append.
 */
function appendTextToRange_(range, text) {
  const values = range.getValues();
  const formulas = range.getFormulas();
  const append = value => asCellText_(String(value) + text);

  if (!formulas.some(row => row.some(Boolean))) {
    range.setValues(values.map(row => row.map(append)));
    return;
  }

  formulas.forEach((row, rowIndex) => {
    let start = 0;
    for (let col = 0; col <= row.length; col++) {
      if (col < row.length && !row[col]) {
        continue;
      }

      if (start < col) {
        const run = values[rowIndex].slice(start, col).map(append);
        range.offset(rowIndex, start, 1, run.length).setValues([run]);
      }
      start = col + 1;
    }
  });
}

// ==================================================
// WEB UTILITIES
// ==================================================

/**
 * Retrieves the HTML title of a web page.
 *
 * @param {string} url Web page URL.
 * @return {string} Page title or N/A.
 * @customfunction
 */
function getTitle(url) {
  if (typeof url !== 'string' || !/^https?:\/\//i.test(url)) {
    return 'N/A';
  }

  try {
    const response = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true
    });

    if (response.getResponseCode() !== 200) {
      return 'N/A';
    }

    const html = response.getContentText();
    const match = html.match(/<title\b[^>]*>([\s\S]*?)<\/title\s*>/i);

    return match
      ? match[1].trim().replace(/\s+/g, ' ')
      : 'N/A';

  } catch (error) {
    console.warn(`getTitle failed: ${error.message}`);
    return 'N/A';
  }
}
