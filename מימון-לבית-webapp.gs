/**
 * מימון לבית — קליטת לידים מטופס "מחזור משכנתא"
 *
 * הוראות פריסה:
 * 1. פתחי Google Sheets חדש → Extensions → Apps Script
 * 2. הדביקי את הקוד הזה (מוחקת את הקוד הריק שכבר שם)
 * 3. Deploy → New deployment → Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. העתיקי את ה-URL שמתקבל → הדביקי אותו בקובץ מימון-לבית.html
 *    במקום SCRIPT_URL
 */

var SHEET_NAME        = 'לידים';
var DRIVE_FOLDER_NAME = 'מימון לבית - דוחות יתרות';
var NOTIFY_EMAIL      = 'M0504191219@gmail.com'; // <-- להחליף למייל שאליו רוצים לקבל התראות
var HEADERS = [
  'תאריך', 'שם פרטי', 'שם משפחה', 'טלפון נייד',
  'כתובת מייל', 'הבנק בו מתנהל המשכנתא', 'דוח יתרות'
];

/**
 * הריצי פונקציה זו פעם אחת ידנית (כפתור ▶ בעורך ה-Apps Script)
 * כדי להכניס את שורת הכותרות לגיליון 1, בלי לחכות לשליחה ראשונה מהטופס.
 */
function setupHeaders() {
  var sh = getOrCreateSheet();
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  sh.getRange(1, 1, 1, HEADERS.length)
    .setBackground('#0a1f44').setFontColor('#ffffff')
    .setFontWeight('bold');
  sh.setFrozenRows(1);
}

function getOrCreateSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  return sh;
}

function doGet() {
  return ContentService
    .createTextOutput('מימון לבית — פעיל ✓')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var sh   = getOrCreateSheet();

    if (sh.getLastRow() === 0) setupHeaders();

    var fileUrl = '';
    if (data.fileBase64) {
      var folder = getOrCreateFolder(DRIVE_FOLDER_NAME);
      var bytes  = Utilities.base64Decode(data.fileBase64);
      var blob   = Utilities.newBlob(
        bytes,
        data.fileMime || 'application/octet-stream',
        (data.lastName || 'ליד') + ' - ' + (data.fileName || 'דוח יתרות')
      );
      var file = folder.createFile(blob);
      fileUrl = file.getUrl();
    }

    var now = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss');

    sh.appendRow([
      now,
      data.firstName || '',
      data.lastName  || '',
      data.phone      || '',
      data.email      || '',
      data.bank        || '',
      fileUrl
    ]);

    sendNotificationEmail(data, fileUrl);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    Logger.log('ERROR: ' + err.message);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * הריצי פונקציה זו פעם אחת ידנית (כפתור ▶) כדי לאשר את הרשאת שליחת המייל.
 * זה גם ישלח מייל בדיקה אמיתי ל-NOTIFY_EMAIL כדי לוודא שהכל עובד.
 */
function testEmail() {
  sendNotificationEmail({
    firstName: 'בדיקה',
    lastName:  'בדיקה',
    phone:     '050-0000000',
    email:     'test@test.com',
    bank:      'לאומי'
  }, '');
}

function getOrCreateFolder(name) {
  var folders = DriveApp.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(name);
}

function sendNotificationEmail(data, fileUrl) {
  var subject = 'ליד חדש מהטופס — ' + (data.firstName || '') + ' ' + (data.lastName || '');

  var plainBody =
    'התקבל ליד חדש מטופס "מחזור משכנתא":\n\n' +
    'שם פרטי: '  + (data.firstName || '') + '\n' +
    'שם משפחה: ' + (data.lastName  || '') + '\n' +
    'טלפון נייד: ' + (data.phone    || '') + '\n' +
    'כתובת מייל: ' + (data.email    || '') + '\n' +
    'בנק: '        + (data.bank     || '') + '\n' +
    (fileUrl ? ('דוח יתרות: ' + fileUrl + '\n') : '');

  MailApp.sendEmail(NOTIFY_EMAIL, subject, plainBody, {
    htmlBody: buildEmailHtml(data, fileUrl)
  });
}

function buildEmailHtml(data, fileUrl) {
  var rows = [
    ['שם פרטי', data.firstName],
    ['שם משפחה', data.lastName],
    ['טלפון נייד', data.phone],
    ['כתובת מייל', data.email],
    ['הבנק בו מתנהל המשכנתא', data.bank]
  ];

  var rowsHtml = rows.map(function (r) {
    return '' +
      '<tr>' +
        '<td style="padding:12px 20px;border-bottom:1px solid #eef1f4;color:#5f7284;font-size:13px;white-space:nowrap;">' + r[0] + '</td>' +
        '<td style="padding:12px 20px;border-bottom:1px solid #eef1f4;color:#16232c;font-size:14px;font-weight:600;">' + (r[1] || '—') + '</td>' +
      '</tr>';
  }).join('');

  var fileRow = fileUrl
    ? '<tr><td colspan="2" style="padding:20px;text-align:center;">' +
        '<a href="' + fileUrl + '" style="display:inline-block;background:#1c7a4d;color:#ffffff;text-decoration:none;font-weight:700;font-size:14px;padding:12px 30px;border-radius:6px;">📄 לצפייה בדוח יתרות</a>' +
      '</td></tr>'
    : '';

  return '' +
    '<div dir="rtl" style="font-family:Arial,Helvetica,sans-serif;background:#f4f5f7;padding:30px 16px;">' +
      '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:520px;margin:0 auto;background:#ffffff;border-radius:10px;overflow:hidden;border:1px solid #e3e5e9;">' +
        '<tr><td style="background:#0d3b26;padding:24px;text-align:center;">' +
          '<div style="color:#ffffff;font-size:19px;font-weight:700;">מימון לבית</div>' +
          '<div style="color:#bfe6cf;font-size:13px;margin-top:6px;">🎉 ליד חדש מטופס מחזור משכנתא</div>' +
        '</td></tr>' +
        '<tr><td style="padding:0;">' +
          '<table role="presentation" width="100%" cellpadding="0" cellspacing="0">' + rowsHtml + fileRow + '</table>' +
        '</td></tr>' +
        '<tr><td style="padding:16px 24px;text-align:center;background:#f9fafb;">' +
          '<div style="color:#8a94a1;font-size:11px;">התקבל אוטומטית מטופס האתר</div>' +
        '</td></tr>' +
      '</table>' +
    '</div>';
}
