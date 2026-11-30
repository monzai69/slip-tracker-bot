// Slip Tracker — send the clinic's daily e-mail ("รายงานประจำวัน LIV CLINIC") to the app.
// Runs in the Gmail account that receives the report, every hour. Only touches e-mails from SENDER
// with that subject; each one sent is labelled so it is sent once. Setup: SETUP_DAILY_REPORT.md
var SENDER = 'support@medisense.cloud';
var SUBJECT = 'รายงานประจำวัน LIV CLINIC';
var LABEL = 'slip-tracker-sent';

function sendDailyReports() {
  var props = PropertiesService.getScriptProperties();
  var url = props.getProperty('APP_URL'), token = props.getProperty('TOKEN');
  if (!url || !token) throw new Error('Set APP_URL and TOKEN in Project Settings → Script properties');
  var label = GmailApp.getUserLabelByName(LABEL) || GmailApp.createLabel(LABEL);
  var threads = GmailApp.search('from:' + SENDER + ' subject:"' + SUBJECT + '" -label:' + LABEL + ' newer_than:45d', 0, 60);
  threads.forEach(function (thread) {
    var allSent = true;
    thread.getMessages().forEach(function (m) {
      if (m.getFrom().indexOf(SENDER) === -1) return;
      var res = UrlFetchApp.fetch(url.replace(/\/$/, '') + '/api/daily-report', {
        method: 'post', contentType: 'application/json', muteHttpExceptions: true,
        headers: { 'x-report-token': token },
        payload: JSON.stringify({ subject: m.getSubject(), html: m.getBody(), date: m.getDate().toISOString() })
      });
      if (res.getResponseCode() !== 200) {
        allSent = false;
        console.log(m.getSubject() + ' → ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 200));
      }
    });
    if (allSent) thread.addLabel(label);
  });
}

// Run once: sends the last 45 days now and checks every hour from then on.
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailyReports') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDailyReports').timeBased().everyHours(1).create();
  sendDailyReports();
}
