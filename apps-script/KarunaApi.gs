// JSON API used by the mobile app. No HTML page is served from this project.
function doGet() {
  return ContentService.createTextOutput('Karuna Apartment API');
}

// Run once from the editor, then copy the key from the execution log
function karunaCreateApiKey() {
  const key = Utilities.getUuid();
  PropertiesService.getScriptProperties().setProperty('KARUNA_API_KEY', key);
  Logger.log(key);
}

function doPost(e) {
  // Only these functions can be called from outside
  const actions = {
    karunaGetData: karunaGetData,
    karunaGetSummary: karunaGetSummary,
    karunaSaveCollections: karunaSaveCollections,
    karunaSaveExpenses: karunaSaveExpenses,
    karunaSaveSummaryPdf: karunaSaveSummaryPdf,
    karunaCreateMonthFromApp: karunaCreateMonthFromApp
  };
  let reply;
  try {
    const request = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KARUNA_API_KEY');
    if (!key || request.key !== key) throw new Error('Unauthorized');
    if (!Object.prototype.hasOwnProperty.call(actions, request.action)) throw new Error('Unknown action');
    reply = { ok: true, result: actions[request.action].apply(null, request.args || []) };
  } catch (err) {
    reply = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(reply)).setMimeType(ContentService.MimeType.JSON);
}
