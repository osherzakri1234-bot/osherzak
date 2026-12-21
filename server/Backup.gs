/**
 * CARGO שטח — גיבוי שבועי של הגיליון
 *
 * קובץ נפרד בפרויקט ה-Apps Script (לא צריך לגעת ב-Code.gs).
 * הפעלה ראשונה: בוחרים installBackup ולוחצים "הפעלה". מאשרים הרשאה ל-Google Drive.
 * כל יום שישי ב-03:00 נוצר עותק של כל הגיליון בתיקייה "CARGO שטח — גיבויים" בדרייב.
 * נשמרים 8 הגיבויים האחרונים (חודשיים). הישנים עוברים לפח.
 *
 * שימו לב: הפונקציה setup מוחקת את כל הטריגרים. אם מריצים setup — להריץ אחריו שוב את installBackup.
 */

const BACKUP_FOLDER_ = 'CARGO שטח — גיבויים';
const BACKUP_KEEP_ = 8;

function weeklyBackup() {
  const ssObj = SpreadsheetApp.getActive() || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  const it = DriveApp.getFoldersByName(BACKUP_FOLDER_);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(BACKUP_FOLDER_);
  const stamp = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'yyyy-MM-dd');
  DriveApp.getFileById(ssObj.getId()).makeCopy('גיבוי ' + ssObj.getName() + ' ' + stamp, folder);
  // מוחקים גיבויים ישנים (משאירים את האחרונים)
  const files = [];
  const fit = folder.getFiles();
  while (fit.hasNext()) files.push(fit.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  files.slice(BACKUP_KEEP_).forEach(f => f.setTrashed(true));
  try { log_('גיבוי', 'נוצר גיבוי ' + stamp + ' · נשמרים ' + Math.min(files.length, BACKUP_KEEP_)); } catch (e) {}
  return stamp;
}

/** מריצים פעם אחת: יוצר גיבוי ראשון עכשיו ומתזמן גיבוי כל יום שישי ב-03:00 */
function installBackup() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'weeklyBackup').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('weeklyBackup').timeBased().onWeekDay(ScriptApp.WeekDay.FRIDAY).atHour(3).inTimezone('Asia/Jerusalem').create();
  const s = weeklyBackup();
  Logger.log('הגיבוי מוכן ✔ גיבוי ראשון: ' + s + '. מעכשיו כל יום שישי ב-03:00, בתיקייה "' + BACKUP_FOLDER_ + '" בדרייב');
}
