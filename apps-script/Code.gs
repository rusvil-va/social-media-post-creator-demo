/**
 * Returns the posting sheet (first tab) as JSON, behind a password.
 * Set APP_PASSWORD under Project Settings > Script properties,
 * then deploy as a Web app and call the URL with ?key=YOUR_PASSWORD
 */
function doGet(e) {
  const password = PropertiesService.getScriptProperties().getProperty('APP_PASSWORD');
  if (!password || !e || !e.parameter || e.parameter.key !== password) {
    return json_({ error: 'Unauthorized' });
  }
  const values = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0].getDataRange().getValues();
  const headers = values.shift() || [];
  const rows = values.map(function (row) {
    const item = {};
    headers.forEach(function (header, i) {
      const name = camelCase_(header);
      if (name && row[i]) item[name] = row[i];
    });
    return item;
  }).filter(function (item) { return Object.keys(item).length; });
  return json_(rows);
}

/** "ghl location id" -> "ghlLocationId" */
function camelCase_(header) {
  return String(header || '').trim().toLowerCase().replace(/\s+(\S)/g, function (_, c) {
    return c.toUpperCase();
  });
}

function json_(value) {
  return ContentService.createTextOutput(JSON.stringify(value)).setMimeType(ContentService.MimeType.JSON);
}
