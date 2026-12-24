// Paste into the response Sheet: Extensions > Apps Script.
// Script properties needed: APP_URL, WEBHOOK_SECRET
function onFormSubmit(e) {
  const p = PropertiesService.getScriptProperties();
  const fields = {};
  Object.keys(e.namedValues).forEach(k => fields[k.trim()] = e.namedValues[k].join(', '));
  const key = e.range.getSheet().getParent().getId() + ':' + e.range.getRow() + ':' + fields['Timestamp'];
  let last = '';
  for (let i = 0; i < 3; i++) {
    try {
      const res = UrlFetchApp.fetch(p.getProperty('APP_URL') + '/webhook/registration', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'X-Webhook-Secret': p.getProperty('WEBHOOK_SECRET') },
        payload: JSON.stringify({ submission_key: key, fields: fields })
      });
      if (res.getResponseCode() === 200) return;
      last = res.getResponseCode() + ' ' + res.getContentText();
    } catch (err) { last = String(err); }
    Utilities.sleep(20000);
  }
  throw new Error('BYOD webhook failed: ' + last);  // Google emails you about failed triggers
}

// Daily IT summary. Add a time-driven trigger for this function (7am to 8am).
function dailyDigest() {
  const p = PropertiesService.getScriptProperties();
  UrlFetchApp.fetch(p.getProperty('APP_URL') + '/webhook/digest', {
    method: 'post', headers: { 'X-Webhook-Secret': p.getProperty('WEBHOOK_SECRET') }
  });
}
