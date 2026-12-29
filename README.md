# Balance for Google Sheets

Balance is a Google Apps Script project for tracking planned and actual expenses in a monthly spreadsheet. Enter an amount beside a description, mark paid amounts in bold, and search across the year from the **Balance** menu.

## Try the sample workbook

[Download Balance sample.ods](Balance%20sample.ods) for a fictional household’s December budget in USD. The `Dec` tab includes income, recurring bills, groceries and savings. The workbook contains sample values only. Install the scripts below to use the Balance menu and custom functions.

1. Import the downloaded file into Google Sheets as a new spreadsheet. Keep the tab name `Dec`.
2. Follow the [script setup](#script-setup) below.
3. Add a blank tab named `Report`, select A1 and choose **Balance → List my purchases**. Authorize the script if prompted.
4. Search for `groceries`. You should see four purchases in A2:B5 totaling **$335.37**.

## Script setup

1. Open **Extensions → Apps Script** in the imported spreadsheet or a blank Google Sheet.
2. Create five script files named `app`, `config`, `expenses`, `purchases` and `utils`. Copy the matching `.gs.js` files into them, save and reload the spreadsheet. The Balance menu works without shortcut setup.

## Try the formulas in a blank spreadsheet

After installing the scripts, name the first tab `Jan` and enter these fictional values in C1:D4. Apply bold to C2 only. Try the formulas below in cells outside the sample range.

| Amount | Description |
| ---: | --- |
| **45** | Groceries market |
| 20 | Groceries delivery |
| 12 | Coffee |

| Formula | Expected result |
| --- | --- |
| `=iSpent(C2:D4, "groceries")` | 65 |
| `=iSpent(C2:D4, "groceries", "delivery")` | 45 |
| `=iSpent(C2:D4, "~groceries,market")` | groceries,market: 45 |
| `=spendingSummary("D2:D4", "groceries")` | You spent 45 on groceries and plan 20 more. |

If your locale uses semicolons between arguments, keep the comma inside the quoted search text. Formatting changes alone may require re-entering the formula to refresh the result.

To test the report with this smaller example, create a separate tab named `Report`, select A1 and choose **Balance → List my purchases**. Search for `groceries`. Expect two rows in A2:B3 with amounts, descriptions and the source month.

## How it works

- **Totals** — `iSpent` reads the supplied values, matches all required terms, rejects any excluded term and rounds the final sum. It includes both paid and planned amounts.
- **Payment status** — `spendingSummary` reads values and font weights from the active sheet. It takes an A1 address and matches a single phrase per filter.
- **Purchase history** — The report searches each existing monthly tab for one case-insensitive phrase. It preserves amount formulas as explanatory text and checks the destination for space, data and merged cells before writing. Keep reports outside monthly tabs to avoid counting results again.

### Monthly tab names

The report automatically recognizes English and Romanian month abbreviations. You can mix them in one spreadsheet without any setup.

| Jan / Ian | Feb | Mar | Apr | May / Mai | Jun / Iun |
| --- | --- | --- | --- | --- | --- |
| Jul / Iul | Aug | Sep | Oct | Nov / Noi | Dec |

The report searches each distinct tab once and skips missing tabs. If two tabs represent the same month, both contribute purchases. Copies of the same transaction on separate tabs will appear twice.

## Source files

| File | Responsibilities |
| --- | --- |
| [app.gs.js](app.gs.js) | Menu, user prompts and sorting macros |
| [config.gs.js](config.gs.js) | Menu name, sorting ranges and supported month abbreviations |
| [expenses.gs.js](expenses.gs.js) | Amount and description pairs, matching, totals and payment status |
| [purchases.gs.js](purchases.gs.js) | Monthly searches and report generation |
| [utils.gs.js](utils.gs.js) | General helpers, spreadsheet operations and web page title lookup |
| [appsscript.json](appsscript.json) | Apps Script runtime, time zone and macro shortcuts |

## Entry points

- **Formulas** — `iSpent`, `spendingSummary`, `SHEETNAME` and `getTitle`.
- **Menu** — `onOpen` registers `appendTextToCell`, `listMyPurchasesDialog` and both sorting commands.
- **Macros** — `sortExpensesDescending` and `sortObservations`.

## Macro setup

Open **Apps Script → Project Settings**, enable **Show "appsscript.json" manifest file in editor**, then return to the editor. For a new project, copy [appsscript.json](appsscript.json) into the manifest and adjust the default time zone (`Europe/Bucharest`) if needed.

For an existing project, merge the two entries into `sheets.macros`, preserving other settings. Update any existing entries for these functions and check for shortcut conflicts. Save, reload the spreadsheet and verify both entries under **Extensions → Macros → Manage macros**.

| Balance command | Default shortcut |
| --- | --- |
| Sort expenses descending | Ctrl+Alt+Shift+1 |
| Sort observations | Ctrl+Alt+Shift+2 |

**Before running the sorting macros**, check your layout. `sortExpensesDescending` sorts each pair from C:D through M:N independently by descending amount in rows 2–28. It also calls `sortObservations` to sort P2:P20 alphabetically. Entries across pairs can change relative positions.

## License

Balance for Google Sheets is released under the [MIT License](LICENSE).
