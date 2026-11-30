// Slip Tracker — send the clinic's daily e-mail ("รายงานประจำวัน LIV CLINIC") to the app.
// Runs in the Gmail account that receives the report, once a night between 01:00 and 02:00 (the
// e-mail comes at 00:25). Only touches e-mails from SENDER with that subject; each one sent is
// labelled, so a night that fails is caught up the next night. Setup: SETUP_DAILY_REPORT.md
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

// Run once: sends the last 45 days now, then every night between 01:00 and 02:00 (Bangkok time).
function setup() {
  if (Session.getScriptTimeZone() !== 'Asia/Bangkok') {
    throw new Error('Set Project Settings → Time zone to (GMT+07:00) Bangkok, then run setup again');
  }
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailyReports') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendDailyReports').timeBased().everyDays(1).atHour(1).create();
  sendDailyReports();
}
