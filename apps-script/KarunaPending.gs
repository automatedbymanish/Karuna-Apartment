const KARUNA_PENDING_SHEET = 'Pending';   // A: Name, B: Amount, C: Month
const KARUNA_RATE = 700;                  // Monthly charge per resident
const KARUNA_NO_DUES = [];                // Names that must never be added, e.g. ['Resident Name']

// Month keys look like "26-10" (year-month), so the year is never lost
function karunaKey_(index) {
  return Math.floor(index / 12) + '-' + ((index % 12) + 1);
}

// Month number 0-11 from "jan", "January" etc., or -1
function karunaMonthNo_(text) {
  const short = String(text).trim().slice(0, 3).toLowerCase();
  return KARUNA_MONTHS.findIndex(function (m) { return m.toLowerCase() === short; });
}

// "jan+feb+mar" or "mar-june" -> [0, 1, 2]
function karunaParseMonths_(text) {
  const months = [];
  String(text).split(/[+,&]/).forEach(function (part) {
    const ends = part.split(/-|\bto\b/i).map(karunaMonthNo_).filter(function (n) { return n > -1; });
    if (!ends.length) return;
    let m = ends[0];
    const last = ends[ends.length - 1];
    months.push(m);
    while (m !== last) {
      m = (m + 1) % 12;
      months.push(m);
    }
  });
  return months;
}

// Month indexes -> "Jan+Feb+Mar" or "Mar-Jun" for 4 or more months in a row
function karunaFormatMonths_(indexes) {
  const list = indexes.slice().sort(function (a, b) { return a - b; });
  const parts = [];
  let start = 0;
  for (let i = 1; i <= list.length; i++) {
    if (i < list.length && list[i] === list[i - 1] + 1) continue;
    const run = list.slice(start, i).map(function (n) { return KARUNA_MONTHS[n % 12]; });
    parts.push(run.length > 3 ? run[0] + '-' + run[run.length - 1] : run.join('+'));
    start = i;
  }
  return parts.join('+');
}

// Paid months are stored in script properties, not as cell notes
function karunaStoreKey_(tabName, name) {
  return 'KP|' + tabName + '|' + name;
}

// Run once: moves old app notes into script properties and removes them
function karunaRemoveNotes() {
  const store = PropertiesService.getScriptProperties();
  SpreadsheetApp.getActive().getSheets().forEach(function (tab) {
    if (!KARUNA_MONTH_TAB.test(tab.getName())) return;
    const names = tab.getRange('B4:B35').getValues();
    tab.getRange('D4:D35').getNotes().forEach(function (note, i) {
      if (note[0].indexOf('KP:') !== 0) return;
      store.setProperty(karunaStoreKey_(tab.getName(), String(names[i][0]).trim()), note[0].slice(3));
      tab.getRange(i + 4, 4).clearNote();
    });
  });
}

// Latest past occurrence of a month, seen from a reference month index
function karunaPastIndex_(month, reference) {
  return reference - ((reference % 12 - month + 12) % 12);
}

// Pending sheet rows mapped by lower-case name
function karunaReadPending_(reference) {
  const sheet = SpreadsheetApp.getActive().getSheetByName(KARUNA_PENDING_SHEET);
  if (!sheet) throw new Error('Sheet "' + KARUNA_PENDING_SHEET + '" not found.');

  const map = {};
  const last = sheet.getLastRow();
  if (last) {
    sheet.getRange(1, 1, last, 3).getDisplayValues().forEach(function (r, i) {
      const name = r[0].trim().toLowerCase();
      if (!name) return;
      map[name] = {
        row: i + 1,
        amount: Number(r[1].replace(/[^\d.]/g, '')) || 0,
        months: karunaParseMonths_(r[2]).map(function (m) { return karunaPastIndex_(m, reference); })
      };
    });
  }
  return { sheet: sheet, map: map };
}

function karunaWritePending_(sheet, entry, name) {
  const text = karunaFormatMonths_(entry.months);
  if (entry.row) {
    sheet.getRange(entry.row, 2, 1, 2).setValues([[entry.amount, text]]);
  } else {
    sheet.appendRow([name, entry.amount, text]);
    entry.row = sheet.getLastRow();
  }
}

// True if the resident already paid for the given month in any recent tab
function karunaIsCovered_(name, target) {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheets().some(function (tab) {
    if (!KARUNA_MONTH_TAB.test(tab.getName())) return false;
    const tabIndex = karunaMonthIndex_(tab.getName());
    if (tabIndex > target || tabIndex < target - 11) return false;

    const range = tab.getRange('B4:D35');
    const values = range.getValues();

    return values.some(function (r, i) {
      if (String(r[0]).trim() !== name || r[1] === '') return false;

      // Entries saved by the app keep exact month keys
      const keys = PropertiesService.getScriptProperties().getProperty(karunaStoreKey_(tab.getName(), name));
      if (keys) return keys.split(',').indexOf(karunaKey_(target)) > -1;

      // Manual entries: months in brackets, else the tab month itself
      const match = String(r[2]).match(/\(([^)]*)\)/);
      if (!match) return tabIndex === target;
      return karunaParseMonths_(match[1]).some(function (m) {
        return tabIndex + ((m - tabIndex % 12 + 18) % 12) - 6 === target;
      });
    });
  });
}

// Adds the closed month to Pending for everyone who has not paid it
function karunaAddPending_(sourceName) {
  const source = SpreadsheetApp.getActive().getSheetByName(sourceName);
  const target = karunaMonthIndex_(sourceName);
  const pending = karunaReadPending_(target);

  source.getRange('B4:B35').getValues().forEach(function (r) {
    const name = String(r[0]).trim();
    if (!name || name.indexOf('*') === 0 || KARUNA_NO_DUES.indexOf(name) > -1) return;

    const entry = pending.map[name.toLowerCase()] || { row: 0, amount: 0, months: [] };
    if (entry.months.indexOf(target) > -1 || karunaIsCovered_(name, target)) return;

    entry.months.push(target);
    entry.amount += KARUNA_RATE;
    karunaWritePending_(pending.sheet, entry, name);
  });
}

// Pending sheet as a list for the app (read only)
function karunaGetPending() {
  const sheet = SpreadsheetApp.getActive().getSheetByName(KARUNA_PENDING_SHEET);
  if (!sheet) throw new Error('Sheet "' + KARUNA_PENDING_SHEET + '" not found.');

  const rows = [];
  let total = 0;
  const last = sheet.getLastRow();
  if (last) {
    sheet.getRange(1, 1, last, 3).getDisplayValues().forEach(function (r) {
      const name = r[0].trim();
      const amount = Number(r[1].replace(/[^\d.]/g, '')) || 0;
      if (!name || !amount) return; // skips the header and cleared dues
      rows.push({ name: name, amount: amount, months: r[2].trim() });
      total += amount;
    });
  }
  return JSON.stringify({ rows: rows, total: total });
}
