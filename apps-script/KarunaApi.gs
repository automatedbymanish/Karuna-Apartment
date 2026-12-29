// JSON API used by the mobile app. No HTML page is served from this project.
function doGet() {
  return ContentService.createTextOutput('Karuna Apartment API');
}

function doPost(e) {
  // Only these functions can be called from outside
  const actions = {
    karunaGetData: karunaGetData,
    karunaGetSummary: karunaGetSummary,
    karunaGetPending: karunaGetPending,
    karunaSaveCollections: karunaSaveCollections,
    karunaSaveExpenses: karunaSaveExpenses,
    karunaSaveSummaryPdf: karunaSaveSummaryPdf,
    karunaCreateMonthFromApp: karunaCreateMonthFromApp
  };
  let reply;
  try {
    const request = JSON.parse(e.postData.contents);
    if (!Object.prototype.hasOwnProperty.call(actions, request.action)) throw new Error('Unknown action');
    reply = { ok: true, result: actions[request.action].apply(null, request.args || []) };
  } catch (err) {
    reply = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(reply)).setMimeType(ContentService.MimeType.JSON);
}
