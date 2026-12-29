const KARUNA_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const KARUNA_MONTH_TAB = /^(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*[- ](\d{2}|\d{4})$/i;

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Karuna')
    .addItem('Create next month', 'karunaCreateNextMonth')
    .addToUi();
}

// Called from the sheet menu
function karunaCreateNextMonth() {
  const ui = SpreadsheetApp.getUi();
  try {
    ui.alert(karunaBuildNextMonth_() + ' created.');
  } catch (err) {
    ui.alert(err.message);
  }
}

// Called from the web app
function karunaCreateMonthFromApp() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const name = karunaBuildNextMonth_();
    SpreadsheetApp.flush();
    return name;
  } finally {
    lock.releaseLock();
  }
}

// Month number used to compare tabs, e.g. Oct-26
function karunaMonthIndex_(name) {
  const match = name.match(KARUNA_MONTH_TAB);
  const month = KARUNA_MONTHS.findIndex(function (m) {
    return m.toLowerCase() === match[1].toLowerCase();
  });
  return (Number(match[2]) % 100) * 12 + month;
}

// Creates the month after the latest tab and forwards only the balance
function karunaBuildNextMonth_() {
  const ss = SpreadsheetApp.getActive();
  const months = ss.getSheets().filter(function (s) {
    return KARUNA_MONTH_TAB.test(s.getName());
  });
  if (!months.length) throw new Error('No month tab found.');

  const source = months.reduce(function (latest, s) {
    return karunaMonthIndex_(s.getName()) > karunaMonthIndex_(latest.getName()) ? s : latest;
  });

  const next = karunaMonthIndex_(source.getName()) + 1;
  const today = new Date();
  const current = (today.getFullYear() % 100) * 12 + today.getMonth();
  if (next > current) throw new Error('Next month has not started yet.');

  const newName = KARUNA_MONTHS[next % 12] + '-' + Math.floor(next / 12);
  if (ss.getSheetByName(newName)) throw new Error(newName + ' already exists.');

  // Move unpaid dues of the closing month to the Pending sheet
  karunaAddPending_(source.getName());

  const sheet = source.copyTo(ss).setName(newName);
  ss.setActiveSheet(sheet);
  ss.moveActiveSheet(source.getIndex() + 1);

  // Clear entries only in the new copy
  sheet.getRange('C4:C35').clearContent();
  sheet.getRange('D4:E35').clearContent().clearNote().setBackground('#ffffff');
  sheet.getRange('G4:L14').clearContent().clearNote();
  sheet.getRange('L4:L14').setBackground('#ffffff');

  // Opening balance = previous month's closing balance
  sheet.getRange('D2').setFormula("='" + source.getName() + "'!K20");

  return newName;
}

// Adds the date when a payment or an expense amount is entered
function karunaStampOnEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (!KARUNA_MONTH_TAB.test(sheet.getName())) return;
  if (e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;

  const row = e.range.getRow();
  const col = e.range.getColumn();
  let target = null;

  if (col === 3 && row >= 4 && row <= 35) target = sheet.getRange(row, 4);    // C -> D
  if (col === 11 && row >= 4 && row <= 14) target = sheet.getRange(row, 12);  // K -> L

  if (!target || e.range.getValue() === '' || target.getValue() !== '') return;

  target.setValue(new Date()).setNumberFormat('dd-MM-yyyy').setBackground('#b7e1cd');
}

// Run this once
function karunaSetupTrigger() {
  const exists = ScriptApp.getProjectTriggers().some(function (t) {
    return t.getHandlerFunction() === 'karunaStampOnEdit';
  });

  if (!exists) {
    ScriptApp.newTrigger('karunaStampOnEdit')
      .forSpreadsheet(SpreadsheetApp.getActive())
      .onEdit()
      .create();
  }
}
