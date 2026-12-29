// Month tabs (latest first), residents and expenses of the selected tab
function karunaGetData(tabName) {
  const ss = SpreadsheetApp.getActive();
  const tabs = ss.getSheets()
    .map(function (s) { return s.getName(); })
    .filter(function (n) { return KARUNA_MONTH_TAB.test(n); })
    .reverse();
  if (!tabs.length) throw new Error('No month tab found.');

  const tab = tabName || tabs[0];
  const sheet = ss.getSheetByName(tab);
  if (!sheet) throw new Error('Tab not found: ' + tab);

  const range = sheet.getRange('A4:D35');
  const values = range.getValues();
  const display = range.getDisplayValues();
  const people = [];
  let floor = '';
  const reference = karunaMonthIndex_(tab);
  const pending = karunaReadPending_(reference).map;

  values.forEach(function (r, i) {
    // Floor cells are merged, so only the first row of each block has a value
    if (String(r[0]).trim()) floor = String(r[0]).trim();

    const name = String(r[1]).trim();
    if (name && name.indexOf('*') !== 0) {
      const due = pending[name.toLowerCase()] || { amount: 0, months: [] };
      people.push({
        row: i + 4, floor: floor, name: name, paid: r[2], paidOn: display[i][3],
        due: due.months.length ? due.amount : 0,
        dueText: karunaFormatMonths_(due.months),
        dueMonths: due.months.map(function (n) { return n % 12; })
      });
    }
  });

  const expenseRange = sheet.getRange('G4:L12');
  const expenseValues = expenseRange.getValues();
  const expenseDisplay = expenseRange.getDisplayValues();
  const expenses = [];
  let freeRows = 0;

  expenseValues.forEach(function (r, i) {
    if (r[0] === '' && r[4] === '') {
      freeRows++;
    } else {
      expenses.push({ description: String(r[0]), amount: r[4], date: expenseDisplay[i][5] });
    }
  });

  // Sent as text so that date values cannot break the response
  return JSON.stringify({ tabs: tabs, tab: tab, month: reference % 12, rate: KARUNA_RATE, people: people, expenses: expenses, freeRows: freeRows });
}

// Saves many payments together: [{row, name, amount, date, months: [0-11]}]
function karunaSaveCollections(tab, entries) {
  return karunaWithLock_(function () {
    const sheet = karunaGetSheet_(tab);
    if (!entries || !entries.length) throw new Error('Enter at least one payment.');

    const reference = karunaMonthIndex_(tab);
    const pending = karunaReadPending_(reference);

    // Validate everything first so nothing is saved partially
    entries.forEach(function (item) {
      if (!(Number(item.amount) > 0)) throw new Error('Invalid amount for ' + item.name + '.');
      if (!/^\d{4}-\d{2}-\d{2}$/.test(item.date)) throw new Error('Select a date for ' + item.name + '.');
      if (!item.months || !item.months.length) throw new Error('Select month(s) for ' + item.name + '.');
      if (String(sheet.getRange(item.row, 2).getValue()).trim() !== item.name) {
        throw new Error('Name does not match. Reload the app.');
      }
      const due = pending.map[item.name.toLowerCase()];
      if (sheet.getRange(item.row, 3).getValue() !== '' && !(due && due.months.length)) {
        throw new Error('Payment already entered for ' + item.name + '.');
      }
    });

    entries.forEach(function (item) {
      const due = pending.map[item.name.toLowerCase()];
      let cleared = 0;

      // Pending month = old due, otherwise current or advance month
      const indexes = item.months.map(function (m) {
        const old = due ? due.months.filter(function (i) { return i % 12 === m; })[0] : undefined;
        if (old !== undefined) {
          cleared++;
          return old;
        }
        // Up to 3 months back is an old month, the rest is advance
        return reference + ((m - reference % 12 + 15) % 12) - 3;
      });

      const amountCell = sheet.getRange(item.row, 3);
      const remarkCell = sheet.getRange(item.row, 4);
      const oldRemark = remarkCell.getDisplayValue();
      const date = item.date.split('-').reverse().join('-'); // dd-MM-yyyy
      const remark = date + '(' + karunaFormatMonths_(indexes) + ')';
      const keys = indexes.map(karunaKey_).join(',');
      const store = PropertiesService.getScriptProperties();
      const storeKey = karunaStoreKey_(tab, item.name);
      const oldKeys = amountCell.getValue() === '' ? '' : store.getProperty(storeKey);
      store.setProperty(storeKey, oldKeys ? oldKeys + ',' + keys : keys);

      amountCell.setValue((Number(amountCell.getValue()) || 0) + Number(item.amount));
      remarkCell.setNumberFormat('@')
        .setValue(oldRemark ? oldRemark + ', ' + remark : remark)
        .setBackground('#b7e1cd');

      if (cleared) {
        due.months = due.months.filter(function (i) { return indexes.indexOf(i) === -1; });
        due.amount = due.months.length ? Math.max(0, due.amount - cleared * KARUNA_RATE) : 0;
        karunaWritePending_(pending.sheet, due, item.name);
      }
    });
    return entries.length + ' payment(s) saved.';
  });
}

// Saves many expenses together: [{description, amount, date}]
function karunaSaveExpenses(tab, entries) {
  return karunaWithLock_(function () {
    const sheet = karunaGetSheet_(tab);
    if (!entries || !entries.length) throw new Error('Enter at least one expense.');

    entries.forEach(function (item) {
      if (!String(item.description).trim() || !(Number(item.amount) > 0)) {
        throw new Error('Enter description and amount in every line.');
      }
      if (!/^\d{4}-\d{2}-\d{2}$/.test(item.date)) throw new Error('Select a date in every line.');
    });

    // Empty expense rows between 4 and 12
    const freeRows = [];
    sheet.getRange('G4:K12').getValues().forEach(function (r, i) {
      if (r[0] === '' && r[4] === '') freeRows.push(i + 4);
    });
    if (entries.length > freeRows.length) {
      throw new Error('Only ' + freeRows.length + ' empty expense row(s) left.');
    }

    entries.forEach(function (item, i) {
      const row = freeRows[i];
      const parts = item.date.split('-').map(Number);
      sheet.getRange(row, 7).setValue(String(item.description).trim());
      sheet.getRange(row, 11).setValue(Number(item.amount));
      sheet.getRange(row, 12)
        .setValue(new Date(parts[0], parts[1] - 1, parts[2]))
        .setNumberFormat('dd-MM-yyyy')
        .setBackground('#b7e1cd');
    });
    return entries.length + ' expense(s) saved.';
  });
}

function karunaGetSheet_(tab) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(tab);
  if (!sheet || !KARUNA_MONTH_TAB.test(tab)) throw new Error('Month tab not found.');
  return sheet;
}

function karunaWithLock_(action) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const result = action();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}