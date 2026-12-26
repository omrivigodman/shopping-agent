// צ'אט למעקב אוזניות. הקוד קשור לגיליון (Extensions > Apps Script).
// Script Properties: GEMINI_API_KEY, ACCESS_CODE, ואופציונלי GEMINI_MODEL.

var REQUESTS = 'בקשות';
var JOURNAL = 'יומן';
var MAX_TEXT = 500;

var SYSTEM = [
  'אתה יועץ קניות לאוזניות. ענה בעברית פשוטה וקצרה.',
  'המטרה: להבין שימוש, תקציב בשקלים ודרישות, ולהחזיר אותם כבקשה למעקב.',
  'שאל רק על מה שחסר, ופעם אחת. אם המשתמש לא יודע, השאר ריק.',
  'אל תמליץ על דגם ואל תציג מחיר או מלאי: את זה עושה סוכן נפרד פעם ביום.',
  'אל תדחוף לקנות. אם אין לך מידע, אמור זאת.',
  'בדרישות כתוב את מה שהמשתמש ביקש, במילים שלו, בלי להוסיף.',
  'ready=true כשיש מספיק כדי להציג סיכום לאישור.',
  'כשהמשתמש שואל על מושג, הסבר לפי בסיס הידע בלבד. אם זה לא שם, אמור שאינך יודע.'
].join('\n');

// בסיס הידע של הצ'אט: מושגים כלליים, בלי דגמים ומחירים
var KNOWLEDGE = [
  'IPX4: עמיד להתזות ולזיעה. IPX5 ו-IPX6: עמידים לזרם מים. אף אחד מהם לא מיועד לשחייה.',
  'ביטול רעשים אקטיבי (ANC): מפחית בעיקר רעש קבוע ונמוך, כמו מזגן או אוטובוס, ופחות דיבור.',
  'אוזניות קשת: יושבות על הראש, בדרך כלל גדולות יותר ועם סוללה ארוכה יותר.',
  'תוך-אוזן: קטנות וניידות, וההתאמה לאוזן משפיעה על הנוחות ועל איכות הצליל.',
  'הולכת עצם: האוזן נשארת פתוחה ושומעים את הסביבה, אבל הבאס חלש יותר.',
  'חוטיות: בלי סוללה לטעון, ודורשות חיבור מתאים במכשיר.',
  'לשיחות חשוב מיקרופון. לריצה חשובה אחיזה יציבה, למשל וו אוזן.'
].join('\n');

var SCHEMA = {
  type: 'OBJECT',
  properties: {
    reply: { type: 'STRING' },
    ready: { type: 'BOOLEAN' },
    use: { type: 'STRING' },
    budget: { type: 'STRING' },
    requirements: { type: 'STRING' }
  },
  required: ['reply', 'ready', 'use', 'budget', 'requirements']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('מעקב אוזניות')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function prop_(name) {
  return PropertiesService.getScriptProperties().getProperty(name);
}

function checkCode_(code) {
  var expected = prop_('ACCESS_CODE');
  if (!expected || String(code) !== expected) throw new Error('קוד הגישה שגוי.');
}

// חיתוך אורך, ומניעת פענוח טקסט של משתמש כנוסחה בגיליון
function clean_(value) {
  var s = String(value == null ? '' : value).slice(0, MAX_TEXT).trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function now_() {
  return Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd HH:mm');
}

function sheet_(name) {
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

function rows_(name) {
  return sheet_(name).getDataRange().getDisplayValues().slice(1);
}

function chat(code, history) {
  checkCode_(code);
  var contents = history.slice(-10).map(function (m) {
    return {
      role: m.role === 'model' ? 'model' : 'user',
      parts: [{ text: String(m.text).slice(0, MAX_TEXT) }]
    };
  });
  var model = prop_('GEMINI_MODEL') || 'gemini-3.5-flash-lite';
  var res = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent',
    {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': prop_('GEMINI_API_KEY') },
      muteHttpExceptions: true,
      payload: JSON.stringify({
        systemInstruction: { parts: [{ text: SYSTEM + '\n\nבסיס ידע:\n' + KNOWLEDGE }] },
        contents: contents,
        generationConfig: { responseMimeType: 'application/json', responseSchema: SCHEMA }
      })
    });
  var status = res.getResponseCode();
  if (status === 429) throw new Error('נגמרה המכסה החינמית כרגע. נסה שוב מאוחר יותר.');
  if (status !== 200) {
    console.error(status + ' ' + res.getContentText());
    throw new Error('המודל לא ענה (שגיאה ' + status + ').');
  }
  return JSON.parse(JSON.parse(res.getContentText()).candidates[0].content.parts[0].text);
}

function saveRequest(code, request) {
  checkCode_(code);
  var budget = String(request.budget || '').replace(/[^\d.]/g, '');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var id = 'R' + ('00' + (rows_(REQUESTS).length + 1)).slice(-3);
    sheet_(REQUESTS).appendRow([
      id, now_(), clean_(request.use), budget ? Number(budget) : '',
      // הטקסט המקורי נשמר כדי שהסוכן יראה גם מה שהמודל השמיט מהסיכום
      clean_(request.requirements) + (request.original ? ' | טקסט מקורי: ' + clean_(request.original) : ''),
      'חדשה', ''
    ]);
    SpreadsheetApp.flush();
    return id;
  } finally {
    lock.releaseLock();
  }
}

function listRequests(code) {
  checkCode_(code);
  var journal = rows_(JOURNAL);
  return rows_(REQUESTS).slice(-10).reverse().map(function (r) {
    var last = journal.filter(function (j) { return j[1] === r[0]; }).pop();
    return {
      id: r[0], use: r[2], budget: r[3], status: r[5], question: r[6],
      route: last ? last[2] : '', reason: last ? last[3] : '',
      model: last ? last[4] : '', price: last ? last[5] : ''
    };
  });
}

function answerQuestion(code, id, answer) {
  checkCode_(code);
  var text = String(answer || '').slice(0, MAX_TEXT).trim();
  if (!text) throw new Error('התשובה ריקה.');
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var data = rows_(REQUESTS);
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] === id && data[i][5] === 'ממתינה לתשובה') {
        var requirements = clean_((data[i][4] ? data[i][4] + ' | ' : '') + 'תשובה: ' + text);
        sheet_(REQUESTS).getRange(i + 2, 5, 1, 3).setValues([[requirements, 'חדשה', '']]);
        SpreadsheetApp.flush();
        return id;
      }
    }
    throw new Error('הבקשה לא ממתינה לתשובה.');
  } finally {
    lock.releaseLock();
  }
}
