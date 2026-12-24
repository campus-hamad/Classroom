/**
 * קלאסרום קמפוס חמ"ד — Apps Script עצמאי (גרסה 1, 24.12.2026)
 * ============================================================
 *
 * ⚠️ קריטי: פרויקט Apps Script חדש ונפרד (לא מוסיפים לפרויקט קיים!),
 * נפתח מתוך חשבון Google שמחובר כ-1002040414@edu-haifa.org.il —
 * אותו חשבון שמריץ את כל שאר הסקריפטים של קמפוס חמ"ד. חשוב שלחשבון
 * הזה תהיה הרשאת עריכה לקובץ תיעוד הנוכחות (CL_ATTEND_SHEET_ID למטה).
 *
 * מה הסקריפט הזה עושה:
 * - דף אחסון: **לא נוגע בכלל** בקובץ תיעוד הנוכחות ובגיליון הראשי —
 *   קורא מהם בלבד (רשימת תלמידים + רשימת קורסים/מורים), בלי לכתוב
 *   אליהם שום דבר. "תוכן קורסים", "הערכות" ו"הגשות" חיות בגיליון חדש
 *   ונפרד משלהן ("קלאסרום קמפוס חמד - נתונים"), שהסקריפט יוצר לבד
 *   בהרצה הראשונה (clGetOrCreateDataSpreadsheet_), כדי לא לערבב נתוני
 *   קלאסרום בתוך קובץ הנוכחות הרגיש/התפעולי.
 * - יוצר לבד (בפעם הראשונה שנדרש) את הגיליון החדש הזה, עם שלוש
 *   הלשוניות "תוכן קורסים", "הערכות" ו"הגשות", ושומר את המזהה שלו
 *   ב-Script Properties כדי לא ליצור אותו שוב בכל קריאה.
 * - הגשות עבודה של תלמידים: מסך נפרד בעמוד.
 * - הרשאות (עודכן 24.12.2026, לבקשת שירה: "צריך שהמורה יקבע ססמה לכל
 *   קלאס ויתן לתלמידים שלו"): **אין יותר ססמה כללית אחת לכל הקמפוס.**
 *   כל קורס (שם קורס+מתחם+רצועה) מקבל ססמה משלו, בלשונית חדשה "ססמאות
 *   קורסים" בגיליון הנתונים. המורה/ה של הקורס (אחרי כניסה באימייל)
 *   קובע/ת ורואה את ססמת הקורס שלו/ה במסך הקורס עצמו ("ניהול ססמת
 *   הקורס"), ונותן/ת אותה לתלמידים שלו/ה (למשל בעל-פה, בקבוצת וואטסאפ
 *   או בקישור השיתוף שבעמוד). תלמיד/ה שנכנס/ת לקורס מזין/ה את ססמת
 *   הקורס הספציפי הזה בלבד — ססמה של קורס אחד לא פותחת קורס אחר.
 *   רשימת הקורסים עצמה (שמות/מורה/שעה — לא מידע רגיש) פתוחה לצפייה בלי
 *   ססמה, כדי שאפשר יהיה לבחור קורס לפני הזנת הססמה שלו.
 *   מורה/ה נכנס/ת עם האימייל שלו/ה בלבד (בלי ססמה), ומקבל/ת גישה מלאה
 *   **רק** לקורסים שהוא/היא משויכ/ת אליהם בשיבוץ הקורסים — זו הגנת שרת
 *   אמיתית (doGet/doPost בודקים את זה בעצמם בכל בקשה), לא רק מסך. יש
 *   למלא את עמודת האימייל בלשונית "מורים" (נוצרת עם שמות המורים מוכנים
 *   מראש). **CL_ADMIN_PASSWORD** היא ססמת-על לשירה בלבד, לבדיקות —
 *   עובדת בכל הקורסים; אין לתת אותה לתלמידים או למורים. לבקשת שירה, היא
 *   לא כתובה בקוד אלא נשמרת במאפייני הסקריפט (ראו סעיף 3 למטה).
 * - יוצר לבד תיקיית Drive ראשית לקבצים שמורים, עם תת-תיקייה לכל
 *   קורס, ומשתף כל קובץ שהועלה כ"כל מי שיש לו את הקישור — צפייה"
 *   (כדי שתלמידים בלי התחברות לחשבון גוגל יוכלו לפתוח).
 * - חושף API פשוט (doGet/doPost) שעמוד ה-GitHub Pages
 *   (קלאסרום-קמפוס-חמד-index.html) קורא ממנו.
 *
 * ================== פריסה (לעשות פעם אחת) ==================
 * 1. extensions.google.com/mcp... לא רלוונטי כאן — פשוט ב-Google
 *    Sheets/Drive תחת חשבון edu-haifa: script.google.com ← New project.
 * 2. להדביק את כל הקוד הזה.
 * 3. לקבוע ססמת-על (לשירה בלבד, לבדיקות — לא ניתנת לתלמידים): בעורך
 *    הסקריפט ← סמל גלגל השיניים "Project Settings" בצד שמאל ← לגלול עד
 *    "Script Properties" ← Add script property ← Property: CL_ADMIN_PASSWORD,
 *    Value: הססמה שבחרת ← Save script properties. ססמת הכניסה בפועל של כל
 *    קורס נקבעת בנפרד ע"י המורה/ה של אותו קורס, בתוך העמוד עצמו, אחרי
 *    כניסה באימייל (לא כאן). אחרי הפריסה, למלא אימיילים בלשונית "מורים"
 *    (ראו למטה).
 * 4. Deploy ▸ New deployment ▸ Web app ▸ Execute as: Me ▸
 *    Who has access: Anyone.
 * 5. להעתיק את כתובת ה-Web app (מסתיימת ב-/exec) ולהדביק אותה
 *    בקובץ קלאסרום-קמפוס-חמד-index.html, במקום CL_API_BASE.
 * 6. בהרצה הראשונה Google יבקש אישור הרשאות (Sheets + Drive) —
 *    לאשר מהחשבון edu-haifa.
 * ============================================================
 */

// ========= הגדרות =========

// ססמת-העל (CL_ADMIN_PASSWORD) לא נשמרת כאן בקוד, אלא במאפייני הסקריפט
// (Project Settings ▸ Script Properties) — לבקשת שירה, כדי שלא תהיה חשופה
// בקוד עצמו. ראו clAdminPassword_() למטה ואת ההוראות בסעיף 3 למעלה.
function clAdminPassword_() {
  return PropertiesService.getScriptProperties().getProperty('CL_ADMIN_PASSWORD') || '';
}

const CL_MAIN_SHEET_ID = '1a7xr86kil66yseNre1cHpFNPj3UYdmY7Zb3arvDh_X8'; // הגיליון הראשי (אנשי קשר, שיבוץ קורסים...)
const CL_ASSIGN_TAB = 'שיבוץ קורסים'; // שם הקורס | מתחם | רצועה | מורה | בית ספר | סטטוס

const CL_ATTEND_SHEET_ID = '1zjxSuGO-lb2bF1qrdiO4k7MZbblJ0qEQ9RjHYEP_Bxo'; // קובץ תיעוד הנוכחות (אותו קובץ כמו AT_SHEET_ID בסקריפט הנוכחות)
const CL_ROSTER_TAB = 'תלמידים'; // קורס מבוקש | בית ספר | כיתה | שם משפחה | שם פרטי | ... | בוטל | רצועה | מגדר | הסרה

const CL_DATA_SHEET_NAME = 'קלאסרום קמפוס חמד - נתונים'; // גיליון חדש ונפרד, נוצר אוטומטית (לא קובץ הנוכחות!)
const CL_CONTENT_TAB = 'תוכן קורסים'; // לשונית בגיליון הנתונים החדש — תוכן שמורים מעלים
const CL_ASSESS_TAB = 'הערכות';       // לשונית בגיליון הנתונים החדש — סטטוס+הערה לכל תלמיד/ה
const CL_SUBMIT_TAB = 'הגשות';        // לשונית בגיליון הנתונים החדש — עבודות שתלמידים מגישים
const CL_TEACHER_TAB = 'מורים';       // לשונית בגיליון הנתונים החדש — שם מורה | אימייל, למילוי ע"י שירה
const CL_COURSE_PW_TAB = 'ססמאות קורסים'; // לשונית בגיליון הנתונים החדש — קורס | מתחם | רצועה | ססמה, כל מורה/ה קובע/ת לקורס שלו/ה
// גיליון קישורי הזום הקיים (אותו גיליון שמשמש את דפי "כניסה לשיעורים" של
// הקמפוס) — נקרא בלבד, לא נכתב אליו. שם המורה | קישור לזום רצועה כללי |
// קישור זום רצועה 2 | קישור זום רצועה 3 | קישור זמני (גובר תמיד) | ...
const CL_ZOOM_SHEET_ID = '1X7rnozi1Lh1o8drj9vUBMmc73jFnJs4aWPFA04nE6EA';
const CL_ZOOM_TAB = 'גיליון1';

const CL_FOLDER_NAME = 'קלאסרום קמפוס חמד - קבצים'; // תיקיית Drive ראשית, נוצרת אוטומטית תחת "האחסון שלי" של החשבון שמריץ

const CL_MAX_FILE_BYTES = 20 * 1024 * 1024; // 20MB — תקרה סבירה לקובץ בודד דרך דפדפן/Apps Script

// ========= נקודות כניסה =========

// פעולות פתוחות לכולם, בלי ססמה: רשימת הקורסים עצמה (שם/מורה/שעה — לא
// מידע רגיש, צריך לראות אותה כדי לדעת איזה קורס לבחור ולהזין לו ססמה),
// וכניסת מורה/ה (שהיא עצמה בדיקת ההרשאה).
const CL_PUBLIC_ACTIONS_GET = { courses: 1, teacherlogin: 1 };

function doGet(e) {
  try {
    const p = e.parameter || {};
    if (!CL_PUBLIC_ACTIONS_GET[p.action] && !clAuthorizedForCourse_(p)) {
      return clJson_({ ok: false, error: 'ססמה שגויה לקורס הזה' });
    }

    switch (p.action) {
      case 'login':
        return clJson_({ ok: true });
      case 'courses':
        return clJson_({ ok: true, courses: clListCourses_() });
      case 'roster':
        return clJson_({ ok: true, students: clListRoster_(p.course, p.track, p.slot) });
      case 'content':
        return clJson_({ ok: true, items: clListContent_(p.course, p.track, p.slot) });
      case 'teacherlogin':
        return clJson_(clTeacherLogin_(p));
      case 'coursepw': // הססמה הנוכחית של הקורס — רק למורה/ת המשויכ/ת, לצורך תצוגה בניהול
        return clJson_(clGetCoursePasswordForTeacher_(p));
      case 'zoom': // קישור הזום של השיעור — נדרשת ססמת הקורס (או אימייל המורה)
        return clJson_({ ok: true, link: clGetZoomLink_(p.teacher, p.slot) });
      case 'assessments': // רשימה מלאה — רק למורה/ת מאומת/ת של הקורס הזה
        if (!clVerifyTeacherForCourse_(p.email, p.course, p.track, p.slot)) {
          return clJson_({ ok: false, error: 'רק המורה/ת של הקורס יכול/ה לצפות ברשימה המלאה' });
        }
        return clJson_({ ok: true, items: clListAssessments_(p.course, p.track, p.slot) });
      case 'myassessment': // הערכה אישית — לכל תלמיד/ה עם ססמת הקורס
        return clJson_({ ok: true, item: clMyAssessment_(p.course, p.track, p.slot, p.student) });
      case 'submissions': // רשימה מלאה — רק למורה/ת מאומת/ת של הקורס הזה
        if (!clVerifyTeacherForCourse_(p.email, p.course, p.track, p.slot)) {
          return clJson_({ ok: false, error: 'רק המורה/ת של הקורס יכול/ה לצפות ברשימה המלאה' });
        }
        return clJson_({ ok: true, items: clListSubmissions_(p.course, p.track, p.slot) });
      case 'mysubmissions': // הגשות אישיות — לכל תלמיד/ה עם ססמת הקורס
        return clJson_({ ok: true, items: clMySubmissions_(p.course, p.track, p.slot, p.student) });
      default:
        return clJson_({ ok: false, error: 'פעולה לא מוכרת' });
    }
  } catch (err) {
    return clJson_({ ok: false, error: 'שגיאת שרת: ' + err });
  }
}

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents || '{}');
    if (!clAuthorizedForCourse_(body)) return clJson_({ ok: false, error: 'ססמה שגויה לקורס הזה' });

    switch (body.action) {
      case 'upload':
        return clJson_(clUploadFile_(body));
      case 'assess': // רק למורה/ת מאומת/ת של הקורס הזה (לא מספיק ססמת הקורס)
        if (!clVerifyTeacherForCourse_(body.email, body.course, body.track, body.slot)) {
          return clJson_({ ok: false, error: 'רק המורה/ת של הקורס יכול/ה לשמור הערכה' });
        }
        return clJson_(clSaveAssessment_(body));
      case 'submit':
        return clJson_(clSubmitWork_(body));
      case 'setcoursepw': // קביעת/שינוי ססמת הכניסה לקורס — רק המורה/ת המשויכ/ת
        return clJson_(clSetCoursePassword_(body));
      default:
        return clJson_({ ok: false, error: 'פעולה לא מוכרת' });
    }
  } catch (err) {
    return clJson_({ ok: false, error: 'שגיאת שרת: ' + err });
  }
}

function clJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ========= קורסים =========

function clListCourses_() {
  const sh = SpreadsheetApp.openById(CL_MAIN_SHEET_ID).getSheetByName(CL_ASSIGN_TAB);
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  const out = [];
  rows.forEach(function (r) {
    const course = r[idx['שם הקורס']];
    if (!course) return;
    out.push({
      course: course,
      track: r[idx['מתחם']] || '',
      slot: String(r[idx['רצועה']] || ''),
      teacher: r[idx['מורה']] || '',
      school: r[idx['בית ספר']] || '',
      status: r[idx['סטטוס']] || ''
    });
  });
  return out;
}

// ========= רשימת תלמידים (מקובץ תיעוד הנוכחות) =========

function clListRoster_(course, track, slot) {
  const sh = SpreadsheetApp.openById(CL_ATTEND_SHEET_ID).getSheetByName(CL_ROSTER_TAB);
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  const out = [];
  rows.forEach(function (r) {
    if (String(r[idx['קורס מבוקש']] || '').trim() !== String(course || '').trim()) return;
    if (String(r[idx['רצועה']] || '').trim() !== String(slot || '').trim()) return;
    if (String(r[idx['מגדר']] || '').trim() !== String(track || '').trim()) return;
    if (idx['בוטל'] !== undefined && r[idx['בוטל']]) return;
    if (idx['הסרה'] !== undefined && r[idx['הסרה']]) return;
    const first = r[idx['שם פרטי']] || '';
    const last = r[idx['שם משפחה']] || '';
    out.push({
      name: (first + ' ' + last).trim(),
      school: r[idx['בית ספר']] || '',
      grade: r[idx['כיתה']] || ''
    });
  });
  // מיון לפי שם, כדי שהרשימה תהיה יציבה בכל טעינה
  out.sort(function (a, b) { return a.name.localeCompare(b.name, 'he'); });
  return out;
}

// ========= גיליון הנתונים הנפרד (לא קובץ הנוכחות!) =========

function clGetOrCreateDataSpreadsheet_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('CL_DATA_SHEET_ID');
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (e) { /* הגיליון נמחק/הוסתר — ניצור חדש למטה */ }
  }
  const ss = SpreadsheetApp.create(CL_DATA_SHEET_NAME);
  props.setProperty('CL_DATA_SHEET_ID', ss.getId());
  // מוחקים את הלשונית הריקה שנוצרת כברירת מחדל, אחרי שיש לנו לשוניות אמיתיות
  const content = ss.insertSheet(CL_CONTENT_TAB);
  content.appendRow(['תאריך', 'קורס', 'מתחם', 'רצועה', 'מורה/מעלה', 'כותרת', 'קישור', 'סוג קובץ']);
  const assess = ss.insertSheet(CL_ASSESS_TAB);
  assess.appendRow(['עודכן בתאריך', 'קורס', 'מתחם', 'רצועה', 'שם תלמיד/ה', 'בית ספר', 'סטטוס', 'הערה', 'עודכן ע"י']);
  const submit = ss.insertSheet(CL_SUBMIT_TAB);
  submit.appendRow(['תאריך הגשה', 'קורס', 'מתחם', 'רצועה', 'שם תלמיד/ה', 'כותרת ההגשה', 'קישור', 'סוג קובץ']);

  const teachers = ss.insertSheet(CL_TEACHER_TAB);
  teachers.appendRow(['שם מורה', 'אימייל']);
  // ממלאים מראש את שמות המורים הידועים משיבוץ הקורסים, כדי שלשירה יישאר
  // רק להוסיף את כתובת המייל של כל אחד/ת (עמודה ריקה).
  try {
    const names = {};
    clListCourses_().forEach(function (c) { if (c.teacher) names[c.teacher] = true; });
    Object.keys(names).sort().forEach(function (name) { teachers.appendRow([name, '']); });
  } catch (e) { /* אם הגיליון הראשי לא זמין כרגע — ממשיכים בלי למלא מראש */ }

  const coursePw = ss.insertSheet(CL_COURSE_PW_TAB);
  coursePw.appendRow(['קורס', 'מתחם', 'רצועה', 'ססמה']);
  // שורה ריקה לכל קורס — הססמה מתמלאת ע"י המורה/ה דרך העמוד (לא ע"י שירה ידנית)
  try {
    clListCourses_().forEach(function (c) {
      coursePw.appendRow([c.course, c.track, c.slot, '']);
    });
  } catch (e) { /* אם הגיליון הראשי לא זמין כרגע — ממשיכים בלי למלא מראש */ }

  const defaultSheet = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
  if (defaultSheet) ss.deleteSheet(defaultSheet);
  return ss;
}

// ========= תוכן קורסים =========

function clGetOrCreateContentSheet_() {
  const ss = clGetOrCreateDataSpreadsheet_();
  let sh = ss.getSheetByName(CL_CONTENT_TAB);
  if (!sh) {
    sh = ss.insertSheet(CL_CONTENT_TAB);
    sh.appendRow(['תאריך', 'קורס', 'מתחם', 'רצועה', 'מורה/מעלה', 'כותרת', 'קישור', 'סוג קובץ']);
  }
  return sh;
}

function clListContent_(course, track, slot) {
  const sh = clGetOrCreateContentSheet_();
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  const out = [];
  rows.forEach(function (r) {
    if (String(r[idx['קורס']] || '').trim() !== String(course || '').trim()) return;
    if (String(r[idx['רצועה']] || '').trim() !== String(slot || '').trim()) return;
    if (String(r[idx['מתחם']] || '').trim() !== String(track || '').trim()) return;
    out.push({
      date: clFormatDate_(r[idx['תאריך']]),
      teacher: r[idx['מורה/מעלה']] || '',
      title: r[idx['כותרת']] || '',
      link: r[idx['קישור']] || '',
      type: r[idx['סוג קובץ']] || ''
    });
  });
  // החדש ביותר קודם
  out.reverse();
  return out;
}

function clUploadFile_(body) {
  if (!body.course || body.slot === undefined) return { ok: false, error: 'חסרים פרטי קורס' };
  if (!body.dataBase64 || !body.fileName) return { ok: false, error: 'חסר קובץ' };

  const decoded = Utilities.base64Decode(body.dataBase64);
  if (decoded.length > CL_MAX_FILE_BYTES) {
    return { ok: false, error: 'הקובץ גדול מדי (מעל 20MB). אפשר להעלות אותו לדרייב ולשתף קישור במקום.' };
  }

  const blob = Utilities.newBlob(decoded, body.mimeType || 'application/octet-stream', body.fileName);
  const folder = clGetOrCreateCourseFolder_(body.course, body.track, body.slot, 'תוכן המורה');
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const sh = clGetOrCreateContentSheet_();
  sh.appendRow([
    new Date(),
    body.course,
    body.track || '',
    body.slot || '',
    body.teacher || '',
    body.title || body.fileName,
    file.getUrl(),
    body.mimeType || ''
  ]);

  return { ok: true, link: file.getUrl() };
}

function clGetOrCreateCourseFolder_(course, track, slot, kind) {
  const root = clGetOrCreateRootFolder_();
  const courseFolderName = course + ' - ' + track + ' - ' + slot;
  let courseFolder;
  const it = root.getFoldersByName(courseFolderName);
  courseFolder = it.hasNext() ? it.next() : root.createFolder(courseFolderName);

  if (!kind) return courseFolder;
  const it2 = courseFolder.getFoldersByName(kind);
  return it2.hasNext() ? it2.next() : courseFolder.createFolder(kind);
}

function clGetOrCreateRootFolder_() {
  const it = DriveApp.getFoldersByName(CL_FOLDER_NAME);
  if (it.hasNext()) return it.next();
  return DriveApp.createFolder(CL_FOLDER_NAME);
}

// ========= הערכות =========

function clGetOrCreateAssessSheet_() {
  const ss = clGetOrCreateDataSpreadsheet_(); // ⚠️ לא קובץ הנוכחות! (תוקן באג — ראו גרסה 2 בתיעוד)
  let sh = ss.getSheetByName(CL_ASSESS_TAB);
  if (!sh) {
    sh = ss.insertSheet(CL_ASSESS_TAB);
    sh.appendRow(['עודכן בתאריך', 'קורס', 'מתחם', 'רצועה', 'שם תלמיד/ה', 'בית ספר', 'סטטוס', 'הערה', 'עודכן ע"י']);
  }
  return sh;
}

function clListAssessments_(course, track, slot) {
  const sh = clGetOrCreateAssessSheet_();
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  const out = [];
  rows.forEach(function (r) {
    if (String(r[idx['קורס']] || '').trim() !== String(course || '').trim()) return;
    if (String(r[idx['רצועה']] || '').trim() !== String(slot || '').trim()) return;
    if (String(r[idx['מתחם']] || '').trim() !== String(track || '').trim()) return;
    out.push({
      student: r[idx['שם תלמיד/ה']] || '',
      school: r[idx['בית ספר']] || '',
      status: r[idx['סטטוס']] || '',
      comment: r[idx['הערה']] || '',
      updatedAt: clFormatDate_(r[idx['עודכן בתאריך']]),
      updatedBy: r[idx['עודכן ע"י']] || ''
    });
  });
  return out;
}

function clSaveAssessment_(body) {
  if (!body.course || !body.student) return { ok: false, error: 'חסרים פרטי קורס/תלמיד' };
  const sh = clGetOrCreateAssessSheet_();
  const rows = sh.getDataRange().getValues();
  const headers = rows[0];
  const idx = clHeaderIndex_(headers);

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (
      String(r[idx['קורס']] || '').trim() === String(body.course).trim() &&
      String(r[idx['רצועה']] || '').trim() === String(body.slot || '').trim() &&
      String(r[idx['מתחם']] || '').trim() === String(body.track || '').trim() &&
      String(r[idx['שם תלמיד/ה']] || '').trim() === String(body.student).trim()
    ) {
      const rowNum = i + 1; // 1-based + header
      sh.getRange(rowNum, idx['עודכן בתאריך'] + 1).setValue(new Date());
      sh.getRange(rowNum, idx['בית ספר'] + 1).setValue(body.school || '');
      sh.getRange(rowNum, idx['סטטוס'] + 1).setValue(body.status || '');
      sh.getRange(rowNum, idx['הערה'] + 1).setValue(body.comment || '');
      sh.getRange(rowNum, idx['עודכן ע"י'] + 1).setValue(body.updatedBy || '');
      return { ok: true, updated: true };
    }
  }

  sh.appendRow([
    new Date(),
    body.course,
    body.track || '',
    body.slot || '',
    body.student,
    body.school || '',
    body.status || '',
    body.comment || '',
    body.updatedBy || ''
  ]);
  return { ok: true, updated: false };
}

// ========= הגשות עבודה (תלמידים) =========
// רק המורה/ה אמור/ה לראות את רשימת ההגשות המלאה — זה נאכף בעמוד (צד לקוח),
// לא ברמת הרשאות השרת, באותו מודל אמון כמו שאר הכלים ללא תז בפרויקט.

function clGetOrCreateSubmitSheet_() {
  const ss = clGetOrCreateDataSpreadsheet_();
  let sh = ss.getSheetByName(CL_SUBMIT_TAB);
  if (!sh) {
    sh = ss.insertSheet(CL_SUBMIT_TAB);
    sh.appendRow(['תאריך הגשה', 'קורס', 'מתחם', 'רצועה', 'שם תלמיד/ה', 'כותרת ההגשה', 'קישור', 'סוג קובץ']);
  }
  return sh;
}

function clListSubmissions_(course, track, slot) {
  const sh = clGetOrCreateSubmitSheet_();
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  const out = [];
  rows.forEach(function (r) {
    if (String(r[idx['קורס']] || '').trim() !== String(course || '').trim()) return;
    if (String(r[idx['רצועה']] || '').trim() !== String(slot || '').trim()) return;
    if (String(r[idx['מתחם']] || '').trim() !== String(track || '').trim()) return;
    out.push({
      student: r[idx['שם תלמיד/ה']] || '',
      title: r[idx['כותרת ההגשה']] || '',
      link: r[idx['קישור']] || '',
      type: r[idx['סוג קובץ']] || '',
      date: clFormatDate_(r[idx['תאריך הגשה']])
    });
  });
  out.reverse();
  return out;
}

function clSubmitWork_(body) {
  if (!body.course || !body.student) return { ok: false, error: 'חסרים פרטי קורס/תלמיד' };
  if (!body.dataBase64 || !body.fileName) return { ok: false, error: 'חסר קובץ' };

  const decoded = Utilities.base64Decode(body.dataBase64);
  if (decoded.length > CL_MAX_FILE_BYTES) {
    return { ok: false, error: 'הקובץ גדול מדי (מעל 20MB).' };
  }

  const blob = Utilities.newBlob(decoded, body.mimeType || 'application/octet-stream', body.fileName);
  const folder = clGetOrCreateCourseFolder_(body.course, body.track, body.slot, 'הגשות תלמידים');
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  const sh = clGetOrCreateSubmitSheet_();
  sh.appendRow([
    new Date(),
    body.course,
    body.track || '',
    body.slot || '',
    body.student,
    body.title || body.fileName,
    file.getUrl(),
    body.mimeType || ''
  ]);

  return { ok: true, link: file.getUrl() };
}

// ========= כניסת מורה/ה לפי אימייל =========
// רק מי שהאימייל שלו/ה רשום בלשונית "מורים" ומשויך לקורס הזה בדיוק
// יכול/ה לראות את הרשימה המלאה של הערכות/הגשות, לשמור הערכה, או לקבוע
// את ססמת הכניסה של הקורס. שאר הפעולות (תוכן, הגשה אישית, צפייה בהערכה
// האישית) פתוחות למי שמזין/ה את ססמת הכניסה הספציפית שהמורה/ה קבע/ה
// לקורס הזה (ראו "ססמת כניסה לתלמידים" למטה) — או למורה/ה עם אימייל.

function clGetOrCreateTeacherSheet_() {
  const ss = clGetOrCreateDataSpreadsheet_();
  let sh = ss.getSheetByName(CL_TEACHER_TAB);
  if (!sh) {
    sh = ss.insertSheet(CL_TEACHER_TAB);
    sh.appendRow(['שם מורה', 'אימייל']);
  }
  return sh;
}

function clFindTeacherNameByEmail_(email) {
  if (!email) return null;
  const sh = clGetOrCreateTeacherSheet_();
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  const target = String(email).trim().toLowerCase();
  for (let i = 0; i < rows.length; i++) {
    const rowEmail = String(rows[i][idx['אימייל']] || '').trim().toLowerCase();
    if (rowEmail && rowEmail === target) return String(rows[i][idx['שם מורה']] || '').trim();
  }
  return null;
}

function clVerifyTeacherForCourse_(email, course, track, slot) {
  const teacherName = clFindTeacherNameByEmail_(email);
  if (!teacherName) return false;
  const match = clListCourses_().some(function (c) {
    return String(c.course).trim() === String(course || '').trim() &&
      String(c.track).trim() === String(track || '').trim() &&
      String(c.slot).trim() === String(slot || '').trim() &&
      String(c.teacher).trim() === teacherName;
  });
  return match;
}

function clTeacherLogin_(p) {
  const teacherName = clFindTeacherNameByEmail_(p.email);
  if (!teacherName) return { ok: false, error: 'לא נמצא מורה/ה עם האימייל הזה. יש לבדוק מול שירה שהאימייל מעודכן בלשונית "מורים".' };
  if (!clVerifyTeacherForCourse_(p.email, p.course, p.track, p.slot)) {
    return { ok: false, error: 'האימייל הזה שייך ל-' + teacherName + ', שאינו/ה המורה/ת של הקורס הזה.' };
  }
  return { ok: true, teacherName: teacherName };
}

// ========= ססמת כניסה לתלמידים, בנפרד לכל קורס (נקבעת ע"י המורה/ה) =========
// עודכן 24.12.2026 לבקשת שירה: כל קורס (שם+מתחם+רצועה) מקבל ססמת תלמידים
// משלו. רק המורה/ה המשויכ/ת לקורס (מאומת/ת באימייל) יכול/ה לראות או לשנות
// את ססמת הקורס שלו/ה — ססמה של קורס אחד לא פותחת קורס אחר.

function clGetOrCreateCoursePwSheet_() {
  const ss = clGetOrCreateDataSpreadsheet_();
  let sh = ss.getSheetByName(CL_COURSE_PW_TAB);
  if (!sh) {
    sh = ss.insertSheet(CL_COURSE_PW_TAB);
    sh.appendRow(['קורס', 'מתחם', 'רצועה', 'ססמה']);
  }
  return sh;
}

function clCoursePwRowIndex_(sh, course, track, slot) {
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][idx['קורס']] || '').trim() === String(course || '').trim() &&
      String(rows[i][idx['מתחם']] || '').trim() === String(track || '').trim() &&
      String(rows[i][idx['רצועה']] || '').trim() === String(slot || '').trim()) {
      return { rowNum: i + 2, pwCol: idx['ססמה'] + 1 }; // +2/+1: שורת כותרות + אינדקס 1-based
    }
  }
  return null;
}

function clGetCoursePassword_(course, track, slot) {
  const sh = clGetOrCreateCoursePwSheet_();
  const found = clCoursePwRowIndex_(sh, course, track, slot);
  if (!found) return '';
  return String(sh.getRange(found.rowNum, found.pwCol).getValue() || '').trim();
}

function clSetCoursePassword_(body) {
  if (!clVerifyTeacherForCourse_(body.email, body.course, body.track, body.slot)) {
    return { ok: false, error: 'רק המורה/ת של הקורס יכול/ה לקבוע את ססמת הכניסה שלו' };
  }
  const newPw = String(body.newPw || '').trim();
  if (!newPw) return { ok: false, error: 'יש להזין ססמה' };
  const sh = clGetOrCreateCoursePwSheet_();
  const found = clCoursePwRowIndex_(sh, body.course, body.track, body.slot);
  if (found) {
    sh.getRange(found.rowNum, found.pwCol).setValue(newPw);
  } else {
    sh.appendRow([body.course, body.track, body.slot, newPw]);
  }
  return { ok: true, pw: newPw };
}

function clGetCoursePasswordForTeacher_(p) {
  if (!clVerifyTeacherForCourse_(p.email, p.course, p.track, p.slot)) {
    return { ok: false, error: 'רק המורה/ת של הקורס יכול/ה לצפות בססמה שלו' };
  }
  return { ok: true, pw: clGetCoursePassword_(p.course, p.track, p.slot) };
}

// ההרשאה האמיתית לכל פעולה שקשורה לקורס ספציפי: או אימייל מורה/ה המשויכ/ת
// לקורס הזה, או ססמת הכניסה שהמורה/ה של הקורס הזה קבע/ה, או ססמת-העל של
// שירה (לבדיקות, עובדת לכל הקורסים).
function clAuthorizedForCourse_(p) {
  const adminPw = clAdminPassword_();
  if (p.pw && adminPw && String(p.pw) === adminPw) return true;
  if (p.email && clVerifyTeacherForCourse_(p.email, p.course, p.track, p.slot)) return true;
  const coursePw = clGetCoursePassword_(p.course, p.track, p.slot);
  if (coursePw && p.pw && String(p.pw).trim() === coursePw) return true;
  return false;
}

// ========= הערכות/הגשות אישיות (לתלמיד/ה, בלי צורך באימייל) =========

function clMyAssessment_(course, track, slot, student) {
  const items = clListAssessments_(course, track, slot);
  return items.find(function (a) { return String(a.student).trim() === String(student || '').trim(); }) || null;
}

function clMySubmissions_(course, track, slot, student) {
  return clListSubmissions_(course, track, slot).filter(function (s) {
    return String(s.student).trim() === String(student || '').trim();
  });
}

// ========= קישור הזום של השיעור (לפי מורה+רצועה, מהגיליון הקיים) =========

function clNormalizeTeacherName_(name) {
  return String(name || '').replace(/["'׳״\-]/g, '').replace(/\s+/g, ' ').trim();
}

function clGetZoomLink_(teacherName, slot) {
  const ss = SpreadsheetApp.openById(CL_ZOOM_SHEET_ID);
  const sh = ss.getSheetByName(CL_ZOOM_TAB) || ss.getSheets()[0];
  const rows = sh.getDataRange().getValues();
  const headers = rows.shift();
  const idx = clHeaderIndex_(headers);
  const target = clNormalizeTeacherName_(teacherName);
  if (!target) return null;

  for (let i = 0; i < rows.length; i++) {
    const rowName = clNormalizeTeacherName_(rows[i][idx['שם המורה']]);
    if (!rowName || rowName !== target) continue;

    const temp = String(rows[i][idx['קישור זמני']] || '').trim();
    if (temp) return temp; // תמיד גובר, כמו בדפי הכניסה לשיעורים הקיימים

    const slotStr = String(slot || '');
    if (slotStr.indexOf('2') !== -1 && idx['קישור זום רצועה 2'] !== undefined) {
      const v = String(rows[i][idx['קישור זום רצועה 2']] || '').trim();
      if (v) return v;
    }
    if (slotStr.indexOf('3') !== -1 && idx['קישור זום רצועה 3'] !== undefined) {
      const v = String(rows[i][idx['קישור זום רצועה 3']] || '').trim();
      if (v) return v;
    }
    const general = idx['קישור לזום רצועה כללי'] !== undefined
      ? String(rows[i][idx['קישור לזום רצועה כללי']] || '').trim() : '';
    return general || null;
  }
  return null;
}

// ========= עזרים =========

function clHeaderIndex_(headers) {
  const idx = {};
  headers.forEach(function (h, i) { idx[String(h).trim()] = i; });
  return idx;
}

function clFormatDate_(d) {
  if (!d) return '';
  try {
    return Utilities.formatDate(new Date(d), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
  } catch (e) {
    return String(d);
  }
}

// ========= בדיקה עצמית =========
// להריץ ידנית מהעורך (לא דרך האתר) כדי לוודא שהחיבור לגיליונות תקין
// לפני הפריסה כ-Web app.
function clSelfTest() {
  Logger.log(JSON.stringify(clListCourses_(), null, 2));
}
