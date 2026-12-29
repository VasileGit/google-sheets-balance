/* purchases.gs */

/**
 * Lists matching purchases across all monthly sheets.
 *
 * @param {string} searchText Case-insensitive phrase.
 */
function listMyPurchases(searchText) {
  listMyPurchasesInSheets(searchText, PURCHASE_MONTHS);
}

/**
 * Writes matching purchases below the active cell.
 * Existing spreadsheet data is not overwritten.
 *
 * @param {string} searchText Case-insensitive phrase.
 * @param {string[]} sheetNames Tabs to search.
 */
function listMyPurchasesInSheets(searchText, sheetNames) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getActiveSheet();
  const activeCell = sheet.getActiveCell();

  const purchases = getPurchasesInSheets(searchText, sheetNames);

  if (purchases.length === 0) {
    spreadsheet.toast('No matching purchases found.');
    return;
  }

  const startRow = activeCell.getRow() + 1;
  const startColumn = activeCell.getColumn();
  const rowCount = purchases.length;
  const columnCount = purchases[0].length;

  if (
    startRow + rowCount - 1 > sheet.getMaxRows() ||
    startColumn + columnCount - 1 > sheet.getMaxColumns()
  ) {
    SpreadsheetApp.getUi().alert(
      'Not enough space for the purchase report.'
    );
    return;
  }

  const outputRange = sheet.getRange(
    startRow,
    startColumn,
    rowCount,
    columnCount
  );

  if (!outputRange.isBlank() || outputRange.isPartOfMerge()) {
    SpreadsheetApp.getUi().alert(
      'The destination contains existing data or merged cells. ' +
      'Please select another location.'
    );
    return;
  }

  // Ensure descriptions beginning with "=" remain text.
  const outputValues = purchases.map(([amount, description]) => [
    amount,
    asCellText_(description)
  ]);

  outputRange.setValues(outputValues);

  spreadsheet.toast(`${rowCount} purchases found.`);
}

/**
 * Collects matching purchases from the specified sheets.
 * Missing sheets are ignored.
 *
 * @param {string} searchText Case-insensitive phrase.
 * @param {string[]} sheetNames Tabs to search.
 * @return {Array<Array<*>>} Purchase records.
 */
function getPurchasesInSheets(searchText, sheetNames) {
  if (
    typeof searchText !== 'string' ||
    !searchText.trim() ||
    !Array.isArray(sheetNames)
  ) {
    return [];
  }

  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const purchases = [];

  for (const sheetName of sheetNames) {
    const sheet = spreadsheet.getSheetByName(sheetName);

    if (sheet) {
      purchases.push(...getPurchasesInSheet(searchText, sheet));
    }
  }

  return purchases;
}

/**
 * Finds purchases in a single sheet.
 *
 * A purchase consists of a numeric amount immediately
 * to the left of a matching text description.
 *
 * Amount formulas are included in the report as text.
 * Matching is case-insensitive.
 *
 * @param {string} searchText Case-insensitive phrase.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet Source tab.
 * @return {Array<Array<*>>} Purchase records.
 */
function getPurchasesInSheet(searchText, sheet) {
  if (typeof searchText !== 'string' || !searchText.trim()) {
    return [];
  }

  const normalizedSearch = searchText.trim().toLowerCase();
  const sheetName = sheet.getName();
  const range = sheet.getDataRange();

  const values = range.getValues();
  const formulas = range.getFormulas();
  const purchases = [];

  visitExpensePairs_(values, (amount, description, row, col) => {
    if (!description.toLowerCase().includes(normalizedSearch)) {
      return;
    }

    const formula = formulas[row][col];
    const prefix = formula ? `[ ${formula} ] | ` : '';
    purchases.push([amount, `${prefix}${description} 📅 ${sheetName}`]);
  });

  return purchases;
}
