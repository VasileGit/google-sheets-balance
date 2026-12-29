/* app.gs */

// ==================================================
// APPLICATION INITIALIZATION
// ==================================================

/**
 * Creates the Balance menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(MENU_NAME)
    .addItem('Append text to cells', 'appendTextToCell')
    .addItem('List my purchases', 'listMyPurchasesDialog')
    .addSeparator()
    .addItem('Sort expenses descending', 'sortExpensesDescending')
    .addItem('Sort observations', 'sortObservations')
    .addToUi();
}

// ==================================================
// USER INTERFACE
// ==================================================

/**
 * Appends user-provided text to the selected cells.
 * Cells containing formulas are not modified.
 */
function appendTextToCell() {
  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    'Append text to cells',
    'Enter your text to append:',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const text = response.getResponseText();
  const range = SpreadsheetApp.getActiveRange();

  if (!range || text === '') {
    return;
  }

  appendTextToRange_(range, text);
}

/**
 * Prompts the user for purchase search text.
 */
function listMyPurchasesDialog() {
  const ui = SpreadsheetApp.getUi();

  const response = ui.prompt(
    'List my purchases',
    'What purchases do you need?',
    ui.ButtonSet.OK_CANCEL
  );

  if (response.getSelectedButton() !== ui.Button.OK) {
    return;
  }

  const searchText = response.getResponseText().trim();

  if (!searchText) {
    ui.alert('Please enter a search term.');
    return;
  }

  listMyPurchases(searchText);
}

// ==================================================
// SPREADSHEET MACROS
// ==================================================

/**
 * Sorts each expense column pair independently,
 * by amount in descending order.
 * Also sorts the observations alphabetically.
 */
function sortExpensesDescending() {
  const sheet = SpreadsheetApp.getActiveSheet();

  for (const address of EXPENSE_RANGES) {
    const range = sheet.getRange(address);

    range.sort({
      column: range.getColumn(),
      ascending: false
    });
  }

  sortObservations();
}

/**
 * Sorts the configured observations range in ascending order.
 */
function sortObservations() {
  const range = SpreadsheetApp.getActiveSheet().getRange(OBSERVATIONS_RANGE);

  range.sort({
    column: range.getColumn(),
    ascending: true
  });
}

/**
 * Preserves existing macro assignments.
 *
 * @deprecated Use sortObservations instead.
 */
function SortObservations() {
  sortObservations();
}
