function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function prop_(n) {
  return PropertiesService.getScriptProperties().getProperty(n);
}
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('incidents') || ss.insertSheet('incidents');
}

function doGet(e) {
  if (!prop_('CODE') || e.parameter.code !== prop_('CODE')) return json_({ erreur: 'code' });
  const s = sheet_(), n = s.getLastRow();
  return json_({ lignes: n ? s.getRange(1, 1, n, 2).getValues().reverse().slice(0, 200) : [] });
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (!prop_('CODE') || d.code !== prop_('CODE')) return json_({ erreur: 'code' });
  if (!/^\d+-[a-z0-9]+$/.test(d.id)) return json_({ erreur: 'id' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let nouveau;
  try {
    const s = sheet_(), n = s.getLastRow();
    const ids = n ? s.getRange(1, 1, n, 1).getValues().map(r => String(r[0])) : [];
    const i = ids.indexOf(d.id);
    nouveau = i < 0;
    const ancien = nouveau ? {} : JSON.parse(s.getRange(i + 1, 2).getValue());
    s.getRange(nouveau ? n + 1 : i + 1, 1, 1, 2)
      .setValues([[d.id, JSON.stringify(Object.assign(ancien, d.fields))]]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (nouveau) {
    try {
      notifier_(d.fields.emission + ' : ' + d.fields.type + ' (' + d.fields.gravite + ')');
    } catch (err) {
      console.error(err.message);
    }
  }
  return json_({ lignes: [] });
}

function notifier_(texte) {
  const r = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Key ' + prop_('ONESIGNAL_KEY') },
    payload: JSON.stringify({
      app_id: prop_('ONESIGNAL_APP_ID'),
      target_channel: 'push',
      included_segments: ['Total Subscriptions'],
      headings: { en: 'Incident antenne' },
      contents: { en: texte }
    })
  });
  console.log(r.getContentText());
}

function testNotification() {
  notifier_('Test : les notifications fonctionnent.');
}
