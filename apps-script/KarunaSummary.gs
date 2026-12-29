const KARUNA_PDF_FOLDER = 'Karuna Apartment Reports';

// Run once from the editor to allow Drive access
function karunaAuthorizeDrive() {
  DriveApp.getRootFolder();
}

function karunaBuildSummary_(tab) {
  const sheet = karunaGetSheet_(tab);
  const people = [];
  const expenses = [];
  let totalCollection = 0;
  let totalExpense = 0;

  sheet.getRange('B4:C35').getValues().forEach(function (r) {
    const name = String(r[0]).trim();
    if (!name || name.indexOf('*') === 0) return;
    people.push({ name: name, amount: r[1] });
    totalCollection += Number(r[1]) || 0;
  });

  sheet.getRange('G4:K12').getValues().forEach(function (r) {
    if (r[0] === '' && r[4] === '') return;
    expenses.push({ description: String(r[0]), amount: r[4] });
    totalExpense += Number(r[4]) || 0;
  });

  return {
    tab: tab,
    people: people,
    expenses: expenses,
    totalCollection: totalCollection,
    totalExpense: totalExpense,
    opening: sheet.getRange('D2').getValue(),
    closing: sheet.getRange('K20').getValue()
  };
}

// Sent as text, same as karunaGetData
function karunaGetSummary(tab) {
  return JSON.stringify(karunaBuildSummary_(tab));
}

function karunaEscape_(text) {
  return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function karunaMoney_(value) {
  return 'Rs. ' + Number(value || 0).toLocaleString('en-IN');
}

// PDF renderer does not support flexbox, so only tables are used
function karunaTable_(title, rows, totalLabel, total) {
  const cell = 'border:1px solid #999;padding:5px 8px;';
  let html = '<h3 style="color:#1a4fb4;margin:16px 0 6px;">' + title + '</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:12px;">';

  rows.forEach(function (r) {
    html += '<tr><td style="' + cell + '">' + karunaEscape_(r[0]) + '</td>' +
      '<td style="' + cell + 'text-align:right;width:30%;">' + r[1] + '</td></tr>';
  });

  return html + '<tr style="background:#e3f0ff;font-weight:bold;"><td style="' + cell + '">' + totalLabel +
    '</td><td style="' + cell + 'text-align:right;">' + total + '</td></tr></table>';
}

function karunaSaveSummaryPdf(tab) {
  const d = karunaBuildSummary_(tab);

  const html = '<html><body style="font-family:Arial,sans-serif;">' +
    '<h2 style="text-align:center;margin:0;">Karuna Apartment</h2>' +
    '<p style="text-align:center;margin:4px 0;">Monthly Summary - ' + karunaEscape_(tab) + '</p>' +
    karunaTable_('Collection', d.people.map(function (p) {
      return [p.name, p.amount === '' ? 'Pending' : karunaMoney_(p.amount)];
    }), 'Total Collection', karunaMoney_(d.totalCollection)) +
    karunaTable_('Expenses', d.expenses.map(function (e) {
      return [e.description, karunaMoney_(e.amount)];
    }), 'Total Expense', karunaMoney_(d.totalExpense)) +
    karunaTable_('Balance', [['Opening Balance', karunaMoney_(d.opening)]],
      'Closing Balance', karunaMoney_(d.closing)) +
    '</body></html>';

  const stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd-MM-yyyy HHmm');
  const pdf = Utilities.newBlob(html, MimeType.HTML, 'summary.html')
    .getAs(MimeType.PDF)
    .setName('Karuna Summary ' + tab + ' ' + stamp + '.pdf');

  const folders = DriveApp.getFoldersByName(KARUNA_PDF_FOLDER);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(KARUNA_PDF_FOLDER);
  return folder.createFile(pdf).getUrl();
}
