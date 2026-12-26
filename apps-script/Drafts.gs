// יוצר טיוטות Gmail מהיומן. לא שולח מייל.
// הנמען קבוע: החשבון שבו הסקריפט רץ (חשבון הבדיקות).

function createDrafts() {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var rows = rows_(JOURNAL);
    var latest = {};
    rows.forEach(function (r, i) { if (r[2] !== 'ללא שינוי') latest[r[1]] = i; });
    var to = Session.getEffectiveUser().getEmail();
    rows.forEach(function (r, i) {
      if (r[7] !== 'ממתינה') return;
      var cell = sheet_(JOURNAL).getRange(i + 2, 8);
      // החלטה ישנה שהוחלפה לא נשלחת לטיוטה
      if (latest[r[1]] !== i) return cell.setValue('הוחלפה');
      var subject = r[2] + ' לבקשה ' + r[1] + ': ' + r[4];
      var body = [
        r[4] + ', ' + r[5] + ' ש"ח',
        r[3],
        'נכון לריצה של ' + r[0] + '. הנתונים מדומים.'
      ].join('\n\n');
      GmailApp.createDraft(to, subject, body);
      cell.setValue('נוצרה');
      SpreadsheetApp.flush();
    });
  } finally {
    lock.releaseLock();
  }
}

// להריץ פעם אחת: מתקין בדיקה כל שעה, ויוצר מיד את הטיוטות הממתינות
function installTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'createDrafts') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('createDrafts').timeBased().everyHours(1).create();
  createDrafts();
}
