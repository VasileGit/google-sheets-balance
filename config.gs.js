/* config.gs */

const MENU_NAME = 'Balance';

// Each pair contains an amount followed by its description.
const EXPENSE_RANGES = Object.freeze([
  'C2:D28',
  'E2:F28',
  'G2:H28',
  'I2:J28',
  'K2:L28',
  'M2:N28'
]);

const OBSERVATIONS_RANGE = 'P2:P20';

// English and Romanian tab names in calendar order, with shared names listed once.
const PURCHASE_MONTHS = Object.freeze([
  'Jan', 'Ian', 'Feb', 'Mar', 'Apr',
  'May', 'Mai', 'Jun', 'Iun', 'Jul', 'Iul',
  'Aug', 'Sep', 'Oct', 'Nov', 'Noi', 'Dec'
]);
