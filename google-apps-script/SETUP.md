# MUUS — კონტაქტების ცხრილის შექმნა

ეს ინსტრუქცია MUUS-ის საიტისთვის კონტაქტების (ელფოსტა, ტელეფონი) შესანახ Google ცხრილს ქმნის. თუ AI ასისტენტს აწვდი: დამეხმარე ქვემოთ მოცემული ნაბიჯების შესრულებაში, ნაბიჯ-ნაბიჯ. კოდი არ შეცვალო.

დაგჭირდება 5 წუთი და შენი Google ანგარიში. ცხრილი შენი იქნება და მხოლოდ შენ დაინახავ.

## ნაბიჯები

1. გახსენი https://sheets.new და ფაილს დაარქვი `MUUS Contacts`.
2. **File → Settings → Time zone**: აირჩიე `(GMT+04:00) Tbilisi` და დააჭირე Save.
3. ფაილი **არავის გაუზიარო**. Share ღილაკს არ შეეხო.
4. **Extensions → Apps Script**. იქ არსებული ტექსტი მთლიანად წაშალე, ჩასვი ქვემოთ მოცემული კოდი და დააჭირე 💾 **Save**.
5. **Deploy → New deployment →** ⚙️ (Select type) **→ Web app**, და მიუთითე:
   - Description: `MUUS contacts`
   - Execute as: **Me**
   - Who has access: **Anyone**
6. დააჭირე **Deploy → Authorize access**, აირჩიე შენი ანგარიში და შემდეგ **Advanced → Go to ... (unsafe) → Allow**.
   ეს გაფრთხილება ჩვეულებრივია, რადგან სკრიპტი შენ შექმენი და Google-ს ჯერ არ შეუმოწმებია. სკრიპტი მხოლოდ ამ ერთ ცხრილში წერს.
7. დააკოპირე **Web app URL**. ის `/exec`-ით მთავრდება.
8. **შემოწმება:** ეს მისამართი ბრაუზერის ახალ ჩანართში გახსენი. უნდა გამოჩნდეს `{"result":"ready"}`. თუ ასეა, ყველაფერი მუშაობს.
9. მისამართი გაუგზავნე იმას, ვინც საიტს აწყობს.

„Who has access: Anyone“ ნიშნავს, რომ საიტს ცხრილში **ჩაწერა** შეუძლია. ჩანაწერებს მაინც მხოლოდ შენ ხედავ.

## მოგვიანებით, თუ სკრიპტს შეცვლი

**Deploy → Manage deployments → ✏️ Edit → Version: New version → Deploy.**
„New deployment“ არ გამოიყენო: ის ახალ მისამართს ქმნის და საიტი ძველ მისამართზე დარჩება.

## კოდი

```javascript
/**
 * MUUS leads -> Google Sheets.
 * Paste into Extensions > Apps Script of the leads spreadsheet,
 * then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *
 * One row per (email, source). Same email + same form again: the row is updated
 * (date, and name/phone if they were empty). Same email + another form: new row.
 */
var SHEET = 'Leads';
var HEAD = ['Created', 'Updated', 'Source', 'Email', 'Name', 'Phone', 'Language', 'Page'];
var SOURCES = ['popup', 'drop', 'sunglasses'];
var EMAIL_RE = /^[^@\s]+@[^@\s]+\.[^@\s]{2,}$/;

// Opening the web app URL in a browser shows {"result":"ready"}: a quick check that the deployment works.
function doGet() {
  return out_('ready');
}

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_('bad json'); }

  // Bot trap: a hidden field that people never see and bots fill in.
  if (d.website) return out_('ok');

  var email = clean_(d.email, 120).toLowerCase();
  var source = clean_(d.source, 20);
  if (!EMAIL_RE.test(email) || SOURCES.indexOf(source) < 0) return out_('invalid');
  var name = clean_(d.name, 80);
  var phone = clean_(d.phone, 25).replace(/[^\d+ ]/g, '');
  var lang = clean_(d.lang, 5);
  var page = clean_(d.page, 60);

  var lock = LockService.getScriptLock();
  lock.waitLock(10000); // two visitors at the same moment must not overwrite each other
  try {
    var sh = sheet_();
    var now = new Date();
    var rows = sh.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      if (String(rows[i][3]).toLowerCase() === email && rows[i][2] === source) {
        sh.getRange(i + 1, 2).setValue(now);
        if (name && !rows[i][4]) sh.getRange(i + 1, 5).setValue(name);
        if (phone && !rows[i][5]) sh.getRange(i + 1, 6).setValue("'" + phone);
        return out_('updated');
      }
    }
    // Leading apostrophe keeps a value from being read as a formula or a number.
    sh.appendRow([now, now, source, "'" + email, name ? "'" + name : '', phone ? "'" + phone : '', lang, page]);
    return out_('added');
  } finally {
    lock.releaseLock();
  }
}

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold');
  }
  return sh;
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function out_(s) {
  return ContentService.createTextOutput(JSON.stringify({ result: s }))
    .setMimeType(ContentService.MimeType.JSON);
}
```
