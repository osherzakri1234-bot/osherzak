/**
 * CARGO שטח — מערכת לסוכן שטח
 * ניו ג'ינס בע"מ
 *
 * הקוד הזה יושב בתוך גוגל שיטס (הרחבות ← Apps Script).
 * הוא מנהל את כל הנתונים בגיליון, שולח הזמנות לפריוריטי,
 * ושולח לבעלים מייל עם תוכנית הבוקר וסיכום סוף יום.
 *
 * הפעלה ראשונה: בחרו בפונקציה setup והריצו אותה פעם אחת.
 */

// ===================== הגדרות קבועות =====================

const TZ = 'Asia/Jerusalem';

// מזהה הגיליון לא כתוב בקוד (הקוד שמור ב-GitHub הציבורי). הוא נשמר במאפייני הסקריפט: SHEET_ID.
// צריך רק אם הסקריפט נוצר מחוץ לגיליון. כדי לשמור אותו: מריצים פעם אחת את saveSheetId מתוך הגיליון.
function ss_() {
  let a = null;
  try { a = SpreadsheetApp.getActive(); } catch (e) {}
  if (a) return a;
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('חסר SHEET_ID במאפייני הסקריפט — הריצו saveSheetId');
  return SpreadsheetApp.openById(id);
}

/** מריצים פעם אחת מהעורך (כשהסקריפט פתוח מתוך הגיליון): שומר את מזהה הגיליון במאפייני הסקריפט */
function saveSheetId() {
  const a = SpreadsheetApp.getActive();
  if (!a) throw new Error('פתחו את הסקריפט מתוך הגיליון (הרחבות ← Apps Script) והריצו שוב');
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', a.getId());
  Logger.log('נשמר ✔ מזהה הגיליון במאפייני הסקריפט');
}

// שמות הלשוניות בגיליון
const SH = {
  SETTINGS: 'הגדרות',
  CUSTOMERS: 'לקוחות',
  PRODUCTS: 'מוצרים',
  PLAN: 'תוכנית_יום',
  VISITS: 'ביקורים',
  ORDERS: 'הזמנות',
  LINES: 'שורות_הזמנה',
  PINGS: 'מיקומים',
  COLL: 'גבייה',
  PORTAL: 'פורטל_משתמשים',
  SITE: 'אתר_מוצרים',
  CLICKS: 'קליקים_מבצעים',
  P_ORDERS: 'פריוריטי_הזמנות',
  P_LINES: 'פריוריטי_שורות',
  LOG: 'יומן',
  ERRORS: 'שגיאות'
};

// כותרות העמודות בכל לשונית (הסדר חשוב)
const HEADERS = {
  'לקוחות': ['מזהה', 'שם', 'סוג עסק', 'סוג לקוח', 'אזור', 'עיר', 'כתובת', 'טלפון', 'איש קשר', 'תפקיד איש קשר', 'דוא"ל', 'סטטוס', 'lat', 'lng', 'הערות', 'קבוצת סוכן', 'לקוח עסקי', 'תנאי תשלום', 'חוב פתוח', 'חוב עודכן', 'מסגרת אשראי', 'אובליגו', 'תנאי תשלום פריוריטי', 'אשראי עודכן'],
  'מוצרים': ['מקט', 'דגם', 'תיאור', 'מידה', 'קטגוריה', 'מחיר', 'פעיל', 'תמונה', 'קישור באתר', 'תיאור באתר', 'מבצע', 'מלאי', 'מלאי עודכן'],
  'אתר_מוצרים': ['מזהה', 'שם', 'מקט', 'קישור', 'תמונה', 'קטגוריות', 'מבצע', 'במלאי באתר', 'צבעים', 'מידות', 'תיאור', 'עודכן'],
  'פורטל_משתמשים': ['מזהה לקוח', 'שם לקוח', 'שם משתמש', 'דוא"ל', 'טלפון', 'סיסמה', 'מלח', 'פעיל', 'בדיקה', 'נשלח מייל', 'כניסה אחרונה', 'הערות', 'הצג אובליגו', 'תשלום בפורטל', 'מבצעים במייל'],
  'קליקים_מבצעים': ['זמן', 'תאריך', 'שבוע', 'מזהה לקוח', 'שם לקוח', 'פעולה'],
  'תוכנית_יום': ['מזהה', 'תאריך', 'סוכן', 'סדר', 'מזהה לקוח', 'שם לקוח', 'שעה מתוכננת', 'מטרה', 'נוצר ב'],
  'ביקורים': ['מזהה', 'תאריך', 'סוכן', 'מזהה לקוח', 'שם לקוח', 'סוג פעילות', 'מתוכנן', 'צק-אין', 'lat', 'lng', 'דיוק GPS (מ)', 'מרחק מהלקוח (מ)', 'צק-אאוט', 'תוצאה', 'סטטוס מכירה', 'סיבה', 'הערות', 'משימת המשך', 'חזרה בתאריך', 'מזהה הזמנה', 'סכום הזמנה לפני מעמ', 'מזהה בקשה'],
  'הזמנות': ['מזהה', 'תאריך', 'שעה', 'סוכן', 'מזהה לקוח', 'שם לקוח', 'אזור', 'מזהה ביקור', 'שורות', 'יחידות', 'סכום משוער', 'הערות', 'סטטוס פריוריטי', 'מספר בפריוריטי', 'שגיאה', 'מקור', 'אסמכתא לקוח', 'תשלום', 'מייל נקלט', 'מייל נשלחה', 'מייל שבועי', 'אישור אשראי', 'נשלח לגשר'],
  'שורות_הזמנה': ['מזהה הזמנה', 'תאריך', 'מזהה לקוח', 'מקט', 'דגם', 'תיאור', 'מידה', 'כמות', 'מחיר', 'סה"כ', 'מחיר מחירון', 'מחיר מוצע'],
  'גבייה': ['מזהה', 'מזהה גבייה', 'תאריך', 'שעה', 'סוכן', 'מזהה לקוח', 'שם לקוח', 'מזהה ביקור', 'מזהה הזמנה', 'אמצעי תשלום', 'סכום', 'תאריך תשלום', 'סיווג', 'הערות', 'התקבל', 'התקבל בתאריך'],
  'מיקומים': ['זמן', 'תאריך', 'שעה', 'סוכן', 'lat', 'lng', 'דיוק (מ)', 'סוללה %', 'סטטוס', 'מקור'],
  'פריוריטי_הזמנות': ['מספר הזמנה', 'תאריך', 'קוד סוכן', 'מזהה לקוח', 'שם לקוח', 'סכום', 'סטטוס', 'מקור', 'עודכן'],
  'פריוריטי_שורות': ['מספר הזמנה', 'תאריך', 'קוד סוכן', 'מזהה לקוח', 'מקט', 'תיאור', 'כמות', 'מחיר', 'סה"כ'],
  'יומן': ['זמן', 'סוג', 'פרטים'],
  'שגיאות': ['זמן', 'מקור', 'אפליקציה', 'סוג', 'משתמש', 'מסך', 'הודעה', 'פרטים', 'מכשיר', 'מחובר לאינטרנט', 'גרסה']
};

// ערכי ברירת מחדל ללשונית ההגדרות (אפשר לשנות בגיליון עצמו)
const DEFAULT_SETTINGS = [
  ['שם הסוכן', 'אפי', 'השם שיופיע בדוחות'],
  ['קוד סוכן', '1234', 'הקוד שאפי מקליד כדי להיכנס לאפליקציה — לשנות!'],
  ['קוד בעלים', '9999', 'הקוד שלכם ללוח המעקב — לשנות!'],
  ['קוד משרד', '', 'קוד כניסה לפקידה במשרד — אותן הרשאות כמו הבעלים. ריק = אין כניסה'],
  ['שם משתמש סוכן', 'efi', 'שם המשתמש של הסוכן בכניסה המשותפת (הסיסמה = קוד סוכן). אפשר גם את "שם הסוכן"'],
  ['שם משתמש בעלים', 'owner', 'שם המשתמש של הבעלים בכניסה המשותפת (הסיסמה = קוד בעלים)'],
  ['שם משתמש משרד', 'office', 'שם המשתמש של המשרד בכניסה המשותפת (הסיסמה = קוד משרד)'],
  ['תנאי תשלום ברירת מחדל', 'שוטף+30', 'לתשלום בתאריך, כשללקוח אין הסכם משלו. דוגמאות: שוטף+30, שוטף+60, 45 ימים, מזומן'],
  ['לקוח בירידה - ימים בלי הזמנה', '30', 'לקוח קבוע שלא הזמין כך וכך ימים — יסומן בירידה'],
  ['לקוח בירידה - ירידה מהממוצע (%)', '30', 'אם ב-30 הימים האחרונים קנה פחות מהממוצע החודשי (שנתי חלקי 12) בכך וכך אחוז — יסומן בירידה'],
  ['פריוריטי - חובות', 'OBLIGO:CUSTNAME:OBLIGO;ACCOUNTS:ACCNAME:BALANCE', 'מאיפה הגשר מושך חוב פתוח: טופס:שדה לקוח:שדה סכום. כמה אפשרויות מופרדות ב-;'],
  ['פורטל - להציג מחירים', 'לא', 'כן / לא — האם לקוחות רואים מחירים בפורטל'],
  ['פורטל - להציג סכום בהזמנות', 'כן', 'כן / לא — סכום כל הזמנה (לפני מע"מ) ב"ההזמנות שלי"'],
  ['פורטל - להציג כמות מלאי', 'לא', 'לא = רק "במלאי / מלאי נמוך / אזל". כן = גם הכמות'],
  ['פורטל - מלאי נמוך', '5', 'מתחת לכמות הזו יופיע "מלאי נמוך"'],
  ['פורטל - שלבי הזמנה', 'התקבלה:טיוטא,טיוטה,הצעת מחיר,אתר,ממתין לאישור|אושרה:אישור סוכן,ממתין לסחורה|בהכנה:בליקוט,בהדפסה,רקמה|נשלחה:בוצעה|סופקה:שולמה', 'איך סטטוס הזמנה בפריוריטי מתורגם לשלב שהלקוח רואה. שלב:סטטוסים בפריוריטי מופרדים בפסיק | שלב הבא'],
  ['פורטל - ערוצים לפי סוכן', '10=סוכן;20=סוכן;40=סוכן;50=סוכן;52=אתר האינטרנט;53=חנות תל אביב', 'דרך מי הוזמן, לפי קוד הסוכן בפריוריטי. למשל: 10=סוכן;31=מרלוג ראשון לציון;32=חנות תל אביב'],
  ['פריוריטי - מלאי', 'LOGPART:PARTNAME:BALANCE;WARHSBAL:PARTNAME:BALANCE;PARTBAL:PARTNAME:BALANCE', 'מאיפה הגשר מושך מלאי: טופס:שדה מק"ט:שדה כמות. כמה אפשרויות מופרדות ב-;'],
  ['פריוריטי - שדות אשראי', 'MAX_CREDIT,MAX_OBLIGO,PAYDES', 'שדות בטופס הלקוחות בפריוריטי: מסגרת אשראי, תקרת אובליגו, תנאי תשלום'],
  ['פורטל - טלפון משרד', '035162898', 'יופיע בפורטל בכפתור "דברו איתנו" (גם לוואטסאפ)'],
  ['פורטל - קישור', 'https://osherzakri1234-bot.github.io/osherzak/', 'הקישור שנשלח ללקוחות במייל — כניסה אחת לכולם (לקוח → פורטל, צוות → אפליקציית שטח)'],
  ['מבצעים שבועיים - פעיל', 'לא', 'כן = כל שבוע נשלח ללקוחות הפורטל מייל עם המבצעים מהאתר. לא = נשלחת רק תצוגה לבעלים'],
  ['מבצעים שבועיים - יום', 'ראשון', 'באיזה יום לשלוח (ראשון–שישי). השעה: 09:00'],
  ['אתר - כתובת', 'https://cargo-new.co.il', 'מהאתר נמשכות תמונות, תיאורים ומבצעים לפורטל'],
  ['Sentry - DSN', 'https://d84d6e9eaea27e422047c7bf22fcbd1a@o4512606436982784.ingest.de.sentry.io/4512606444847184', 'כתובת הפרויקט ב-Sentry (cargo-field). שגיאות שרת נשלחות גם לשם. ריק = רק לגיליון ולמייל'],
  ['ניטור - דקות בלי גשר', '60', 'אחרי כמה דקות בלי דיווח מהגשר במשרד נשלחת התראה'],
  ['ניטור - דקות בלי מיקום', '60', 'בשעות העבודה (א׳–ה׳ 09:00–18:00): אחרי כמה דקות בלי מיקום מהטלפון של הסוכן נשלחת התראה'],
  ['ניטור שגיאות - מיילים', '', 'למי נשלחת התראה כשמשהו נשבר באפליקציה, בפורטל או בשרת. ריק = לחשבון הגוגל שמריץ את הסקריפט'],
  ['ניטור אתר - מיילים', '', 'למי נשלחת התראה כשהאתר נופל. ריק = למיילים של הבעלים'],
  ['פערי קטלוג - מיילים', '', 'למי לשלוח רשימת מק"טים שמופיעים בקטלוגים ולא קיימים בפריוריטי (למשל רונדה). ריק = לבעלים'],
  ['ימים שנחשבים מזומן', '3', 'תשלום בתאריך עד כמה ימים קדימה נחשב כאילו שולם במקום'],
  ['מיילים של הבעלים', '', 'מופרדים בפסיק. לכאן יישלחו תוכנית הבוקר והסיכום היומי'],
  ['שעת סיכום יומי', '18', 'באיזו שעה נשלח מייל סיכום היום (0-23)'],
  ['שעת בדיקת תוכנית', '9', 'אם עד השעה הזו לא הוגשה תוכנית — יישלח לכם מייל תזכורת'],
  ['מרחק חשוד (מטר)', '300', 'צק-אין רחוק מהלקוח יותר מזה יסומן באדום'],
  ['פריוריטי - חיבור דרך', 'גשר', 'גשר = תוכנת הגשר במחשב במשרד (פריוריטי חוסם שרתים מחו"ל). ישיר = ישירות מגוגל'],
  ['פריוריטי - פעיל', 'לא', 'כן / לא. כל עוד "לא" — ההזמנות נשמרות בגיליון בלבד'],
  ['פריוריטי - כתובת שרת', '', 'לדוגמה: https://p.priority-connect.online  (בלי / בסוף)'],
  ['פריוריטי - קובץ tabula', 'tabula.ini', 'בדרך כלל tabula.ini'],
  ['פריוריטי - חברה', '', 'שם החברה בפריוריטי (למשל demo)'],
  ['פריוריטי - משתמש', '', 'שם משתמש API (לא צריך אם משתמשים ב-Token)'],
  ['פריוריטי - טוקן', '', 'הדביקו כאן את ה-Personal Access Token. בהרצה הבאה הוא עובר למקום מאובטח ונמחק מהגיליון'],
  ['פריוריטי - שדה אסמכתא', '', 'שם השדה בהזמנת לקוח בפריוריטי שאליו נכתב מזהה ההזמנה מהאפליקציה (למשל REFERENCE). ריק = לא נשלח. לבדוק מול משעול לפני שממלאים'],
  ['פריוריטי - הערה בהזמנה', 'הזמנת סוכן שטח - אפליקציה', 'הטקסט שיירשם בפרטי ההזמנה בפריוריטי'],
  ['פריוריטי - קודי סוכן', '10,20', 'קודי הסוכן של אפי בפריוריטי. 10 = לקוחות הבסיס, 20 = לקוחות שהועברו אליו'],
  ['קבוצה 10 - שם', 'לקוחות בסיס', 'השם שיוצג בדוחות לסוכן 10'],
  ['קבוצה 20 - שם', 'לקוחות שהועברו', 'השם שיוצג בדוחות לסוכן 20'],
  ['קבוצה 20 - תאריך העברה', '', 'מתי הלקוחות של סוכן 20 הועברו לאפי (YYYY-MM-DD) — להשוואת לפני/אחרי'],
  ['פריוריטי - היסטוריה מתאריך', '2024-01-01', 'מאיזה תאריך למשוך הזמנות היסטוריות מפריוריטי'],
  ['פריוריטי - משיכה אחרונה', '', 'מתמלא אוטומטית']
];
// הסיסמה לפריוריטי לא נשמרת בגיליון — רק במאפייני הסקריפט (ראו setPriorityPassword)

// שמות השדות בפריוריטי. אם אצלכם השדות שונים — משנים רק כאן.
const PRIORITY_FIELDS = {
  ordersForm: 'ORDERS',
  orderCust: 'CUSTNAME',
  orderDetails: 'DETAILS',
  orderItemsSub: 'ORDERITEMS_SUBFORM',
  itemPart: 'PARTNAME',
  itemQty: 'TQUANT',
  orderNumber: 'ORDNAME',
  customersForm: 'CUSTOMERS',
  custSelect: 'CUSTNAME,CUSTDES,PHONE,ADDRESS,STATE,AGENTCODE,GPSX,GPSY',
  partsForm: 'LOGPART',
  partSelect: 'PARTNAME,PARTDES',
  custAgent: 'AGENTCODE',           // סוכן הלקוח בכרטיס הלקוח
  orderAgent: 'AGENTCODE',          // סוכן בהזמנה
  orderDate: 'CURDATE',
  orderCustName: 'CDES',
  orderTotal: 'TOTPRICE',           // סה"כ הזמנה (אם אצלכם השדה אחר — משנים כאן)
  orderStatus: 'ORDSTATUSDES',
  itemDesc: 'PDES',
  itemPrice: 'PRICE'
};

// הרשימות מקובץ "בקרת סוכן" (ניו ג'ינס)
const REGIONS = ['צפון', 'חיפה והקריות', 'שרון', 'מרכז', 'ירושלים', 'שפלה', 'דרום', 'אילת', 'אחר'];
const CUSTOMER_STAGES = ['לקוח קיים', 'לקוח חדש', 'לקוח פוטנציאלי'];
const ACTIVITY_TYPES = ['ביקור לקוח', 'פגישה', 'שיחת טלפון', 'פגישה מקוונת', 'דוא"ל'];
const PHYSICAL_TYPES = ['ביקור לקוח', 'פגישה'];
const SALE_STATUSES = ['פתוח', 'נשלחה הצעת מחיר', 'במשא ומתן', 'התקבלה הזמנה', 'לא מעוניין', 'נסגר ללא הזמנה'];
const CLOSED_STATUSES = ['התקבלה הזמנה', 'לא מעוניין', 'נסגר ללא הזמנה'];
const NO_ORDER_REASONS = ['יש מלאי', 'המחיר', 'בעל העסק לא היה', 'יזמין בטלפון', 'נקודה חדשה - בתהליך', 'עונה חלשה', 'עבר למתחרה', 'אחר'];

// ===================== אפליקציית ווב =====================

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.approve || p.reject) return HtmlService.createHtmlOutput(creditDecision_(p.approve || p.reject, !!p.approve, p.sig)).setTitle('CARGO — אישור אשראי');
  if (p.sc) return HtmlService.createHtmlOutput(salesClick_(p.sc, p.k, p.w)).setTitle('CARGO');
  if (p.unsub) return HtmlService.createHtmlOutput(salesUnsub_(p.unsub, p.k)).setTitle('CARGO — הסרה');
  try {
    return HtmlService.createTemplateFromFile('Index').evaluate()
      .setTitle('CARGO שטח')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    // אין קובץ Index בפרויקט — מעבירים לאפליקציה ב-GitHub (קישור אחד לכולם)
    const link = String(setting_('פורטל - קישור') || 'https://osherzakri1234-bot.github.io/osherzak/');
    return HtmlService.createHtmlOutput('<meta name="viewport" content="width=device-width,initial-scale=1"><div dir="rtl" style="font-family:Arial;text-align:center;padding:60px 20px">' +
      '<div style="font-size:34px;font-weight:900;color:#952f33;letter-spacing:1px">CARGO</div><p style="color:#666">זו כתובת השרת. האפליקציה נמצאת כאן:</p>' +
      '<a href="' + esc_(link) + '" target="_top" style="display:inline-block;background:#952f33;color:#fff;padding:16px 34px;border-radius:12px;text-decoration:none;font-weight:bold;font-size:18px">לכניסה לאפליקציה</a>' +
      '<p style="color:#999;font-size:13px;margin-top:22px" dir="ltr">' + esc_(link) + '</p></div>').setTitle('CARGO');
  }
}

/** דיווחי מיקום מאפליקציית האנדרואיד (כל 30 דקות בשעות העבודה) */
function doPost(e) {
  let res;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'clientError') return ContentService.createTextOutput(JSON.stringify(clientError_(req.data || {}))).setMimeType(ContentService.MimeType.JSON);
    if (String(req.action || '').indexOf('portal') === 0) return ContentService.createTextOutput(JSON.stringify(portal_(req))).setMimeType(ContentService.MimeType.JSON);
    if (String(req.action || '').indexOf('bridge') === 0) return ContentService.createTextOutput(JSON.stringify(bridge_(req))).setMimeType(ContentService.MimeType.JSON);
    const role = pinRole_(req.pin);
    if (!role) res = { ok: false, error: pinLocked_() ? 'יותר מדי ניסיונות כניסה. נסו שוב בעוד 15 דקות' : 'קוד שגוי' };
    else if (req.action === 'ping') res = { ok: true, data: savePing_(req.data || {}) };
    else res = api(req);
  } catch (err) {
    res = { ok: false, error: err.message };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

function savePing_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    // דיווח שנשמר בטלפון בזמן שלא הייתה קליטה — נרשם בשעה שבה נמדד (עד 24 שעות אחורה)
    let at = now_();
    const m = String(d.measuredAt || '').match(/^\d{4}-\d\d-\d\d \d\d:\d\d$/);
    if (m) { const ago = minutesSince_(d.measuredAt); if (ago >= 0 && ago <= 1440) at = String(d.measuredAt); }
    const row = {
      'זמן': at, 'תאריך': at.slice(0, 10), 'שעה': at.slice(11), 'סוכן': setting_('שם הסוכן'),
      'lat': d.lat || '', 'lng': d.lng || '', 'דיוק (מ)': d.acc || '', 'סוללה %': d.battery >= 0 ? d.battery : '',
      'סטטוס': d.status === 'ok' ? 'תקין' : (d.status || ''), 'מקור': d.source || ''
    };
    appendRows_(SH.PINGS, [row]);
    return row;
  } finally { lock.releaseLock(); }
}

/** נקודת כניסה אחת לכל הבקשות מהאפליקציה */
function api(req) {
  try {
    req = req || {};
    if (req.action === 'clientError') return clientError_(req.data || {});
    const role = pinRole_(req.pin);
    if (!role) return { ok: false, error: pinLocked_() ? 'יותר מדי ניסיונות כניסה. נסו שוב בעוד 15 דקות' : 'קוד שגוי' };
    const d = req.data || {};
    const agentOnly = ['savePlan', 'checkIn', 'finishVisit', 'addCustomer'];
    const adminOnly = ['dashboard', 'resendOrder', 'syncPriority', 'markPaid'];
    if (adminOnly.indexOf(req.action) > -1 && role !== 'admin') return { ok: false, error: 'אין הרשאה' };
    if (agentOnly.indexOf(req.action) > -1 && role !== 'agent' && role !== 'admin') return { ok: false, error: 'אין הרשאה' };

    switch (req.action) {
      case 'login': return { ok: true, role: role, agent: setting_('שם הסוכן') || 'סוכן', reasons: NO_ORDER_REASONS,
        lists: { regions: REGIONS, stages: CUSTOMER_STAGES, activityTypes: ACTIVITY_TYPES, physicalTypes: PHYSICAL_TYPES, saleStatuses: SALE_STATUSES, cashDays: Number(setting_('ימים שנחשבים מזומן') || 3), defaultTerms: setting_('תנאי תשלום ברירת מחדל') || 'שוטף+30' } };
      case 'bootstrap': return { ok: true, data: withReadCache_(bootstrap_) };
      case 'savePlan': return { ok: true, data: savePlan_(d) };
      case 'checkIn': return { ok: true, data: checkIn_(d) };
      case 'finishVisit': return { ok: true, data: finishVisit_(d) };
      case 'addCustomer': return { ok: true, data: addCustomer_(d) };
      case 'dashboard': return { ok: true, data: withReadCache_(() => dashboard_(d)) };
      case 'resendOrder': resetOrderForResend_(d.orderId); return { ok: true, data: sendOrderToPriority_(d.orderId) };
      case 'syncPriority': return { ok: true, data: syncFromPriority() };
      case 'markPaid': return { ok: true, data: markPaid_(d) };
      default: return { ok: false, error: 'פעולה לא מוכרת' };
    }
  } catch (err) {
    log_('שגיאה', (req && req.action) + ': ' + err.message);
    serverError_('אפליקציית שטח', (req && req.action) || '', err);
    return { ok: false, error: err.message };
  }
}

/** שם משתמש + סיסמה של צוות → התפקיד ('agent' / 'admin'), או null */
function fieldRoleFor_(user, pass) {
  const u = String(user || '').trim().toLowerCase(); if (!u) return null;
  const is = (k, def) => { const v = String(setting_(k) || def || '').trim().toLowerCase(); return v && v === u; };
  const code = (k) => String(setting_(k) || '').trim();
  const p = String(pass || '').trim(); if (!p) return null;
  if ((is('שם משתמש סוכן', 'efi') || is('שם הסוכן')) && p === code('קוד סוכן')) return 'agent';
  if (is('שם משתמש בעלים', 'owner') && p === code('קוד בעלים')) return 'admin';
  if (is('שם משתמש משרד', 'office') && code('קוד משרד') && p === code('קוד משרד')) return 'admin';
  return null;
}

// הגבלת ניסיונות לקוד הכניסה (חוקה VII): אחרי 30 קודים שגויים ב-15 דקות — נעילה ל-15 דקות ומייל התראה.
// הקודים קצרים, ולכן בלי הגבלה אפשר לנחש אותם מבחוץ.
const PIN_MAX_FAILS_ = 30;
function pinLocked_() { return Number(CacheService.getScriptCache().get('pin_fails') || 0) >= PIN_MAX_FAILS_; }
function pinRole_(pin) {
  if (pinLocked_()) return null;
  const role = roleForPin_(pin);
  if (!role && String(pin || '').trim()) {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get('pin_fails') || 0) + 1;
    cache.put('pin_fails', String(n), 900);
    if (n === PIN_MAX_FAILS_) {
      log_('אבטחה', 'נעילת כניסה: ' + n + ' קודים שגויים ב-15 דקות');
      serverError_('אבטחה', 'login', { name: 'SecurityAlert', message: 'נעילת כניסה: ' + n + ' קודים שגויים ב-15 דקות. אם זה לא אתם — כדאי להחליף את קודי הכניסה בלשונית ההגדרות' });
    }
  }
  return role;
}

function roleForPin_(pin) {
  pin = String(pin || '').trim();
  if (!pin) return null;
  if (pin === String(setting_('קוד בעלים'))) return 'admin';
  const office = String(setting_('קוד משרד') || '').trim();
  if (office && pin === office) return 'admin';
  if (pin === String(setting_('קוד סוכן'))) return 'agent';
  return null;
}

// ===================== פעולות הסוכן =====================

function bootstrap_() {
  const today = today_();
  const customers = readTable_(SH.CUSTOMERS).filter(c => c['מזהה'] || c['שם']);
  const products = readTable_(SH.PRODUCTS).filter(p => p['מקט'] && String(p['פעיל']).trim() !== 'לא');

  // מתי ביקרנו אחרון אצל כל לקוח
  const lastVisit = {};
  readTable_(SH.VISITS).forEach(v => {
    const id = String(v['מזהה לקוח']);
    if (!lastVisit[id] || v['תאריך'] > lastVisit[id]) lastVisit[id] = v['תאריך'];
  });
  customers.forEach(c => { c._last = lastVisit[String(c['מזהה'])] || ''; });

  return {
    today: today,
    followUps: openFollowUps_(readTable_(SH.VISITS), customers),
    customers: customers,
    products: products,
    plan: readTable_(SH.PLAN).filter(r => r['תאריך'] === today).sort((a, b) => Number(a['סדר']) - Number(b['סדר'])),
    visits: readTable_(SH.VISITS).filter(r => r['תאריך'] === today),
    orders: readTable_(SH.ORDERS).filter(r => r['תאריך'] === today),
    insights: custInsights_(customers),
    openPayments: openPayments_(),
    hot: salesHotList_(7)
  };
}

function savePlan_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const today = today_();
    const agent = setting_('שם הסוכן');
    const before = {};
    readTable_(SH.PLAN).filter(r => r['תאריך'] === today).forEach(r => before[String(r['מזהה לקוח'])] = 1);
    deleteRowsWhere_(SH.PLAN, r => r['תאריך'] === today);
    const stops = d.stops || [];
    const created = now_();
    const rows = stops.map((s, i) => ({
      'מזהה': uid_('P'), 'תאריך': today, 'סוכן': agent, 'סדר': i + 1,
      'מזהה לקוח': s.custId, 'שם לקוח': s.custName, 'שעה מתוכננת': s.time || '',
      'מטרה': s.purpose || '', 'נוצר ב': created
    }));
    appendRows_(SH.PLAN, rows);
    log_('תוכנית', stops.length + ' עצירות');
    const isUpdate = !!d.isUpdate || Object.keys(before).length > 0;
    const added = isUpdate ? rows.filter(r => !before[String(r['מזהה לקוח'])]).map(r => String(r['מזהה לקוח'])) : [];
    try { emailPlan_(rows, isUpdate, added); } catch (e) { log_('מייל', 'נכשל: ' + e.message); }
    return rows;
  } finally { lock.releaseLock(); }
}

function checkIn_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    // אותה בקשה שנשלחה שוב (תשובה שאבדה בדרך) — מחזירים את הביקור שכבר נוצר
    if (d.reqId) {
      const dup = readTable_(SH.VISITS).find(v => v['מזהה בקשה'] === String(d.reqId));
      if (dup) return dup;
    }
    let distance = '';
    const type = d.type || 'ביקור לקוח';
    const physical = PHYSICAL_TYPES.indexOf(type) > -1;
    if (!physical) { d.lat = ''; d.lng = ''; d.acc = ''; }
    if (physical && !d.lat) {
      // אין GPS מהדפדפן — לוקחים דיווח רקע מהדקות האחרונות, אם יש
      const recent = readTable_(SH.PINGS).filter(p => p['תאריך'] === today_() && p.lat).pop();
      if (recent && minutesSince_(recent['זמן']) <= 15) { d.lat = recent.lat; d.lng = recent.lng; d.acc = recent['דיוק (מ)']; }
    }
    const custSheet = sheet_(SH.CUSTOMERS);
    const custs = readTable_(SH.CUSTOMERS);
    const idx = custs.findIndex(c => String(c['מזהה']) === String(d.custId));
    if (idx > -1 && d.lat) {
      const c = custs[idx];
      if (c.lat && c.lng) {
        distance = Math.round(haversine_(Number(c.lat), Number(c.lng), Number(d.lat), Number(d.lng)));
      } else {
        // ביקור ראשון עם GPS — לומדים את מיקום הלקוח
        const h = HEADERS[SH.CUSTOMERS];
        custSheet.getRange(idx + 2, h.indexOf('lat') + 1, 1, 2).setValues([[String(d.lat), String(d.lng)]]);
      }
    }
    const visit = {
      'מזהה': uid_('V'), 'תאריך': today_(), 'סוכן': setting_('שם הסוכן'),
      'מזהה לקוח': d.custId, 'שם לקוח': d.custName, 'סוג פעילות': type, 'מתוכנן': d.planned ? 'כן' : 'לא',
      'צק-אין': now_(), 'lat': d.lat || '', 'lng': d.lng || '', 'דיוק GPS (מ)': d.acc ? Math.round(d.acc) : '',
      'מרחק מהלקוח (מ)': distance, 'צק-אאוט': '', 'תוצאה': 'בביקור', 'סטטוס מכירה': '', 'סיבה': '', 'הערות': '', 'משימת המשך': '', 'חזרה בתאריך': '', 'מזהה הזמנה': '', 'סכום הזמנה לפני מעמ': '', 'מזהה בקשה': d.reqId ? String(d.reqId) : ''
    };
    appendRows_(SH.VISITS, [visit]);
    // ביקור פיזי שלא היה בתוכנית — מוסיפים לתוכנית ושולחים לבעלים תוכנית מעודכנת
    if (physical && !d.planned) {
      try { addUnplannedToPlan_(visit); } catch (e) { log_('תוכנית', 'עדכון תוכנית נכשל: ' + e.message); }
    }
    return visit;
  } finally { lock.releaseLock(); }
}

function addUnplannedToPlan_(visit) {
  const today = today_();
  const plan = readTable_(SH.PLAN).filter(r => r['תאריך'] === today);
  if (plan.some(r => String(r['מזהה לקוח']) === String(visit['מזהה לקוח']))) return;
  const row = { 'מזהה': uid_('P'), 'תאריך': today, 'סוכן': visit['סוכן'], 'סדר': plan.length + 1, 'מזהה לקוח': visit['מזהה לקוח'], 'שם לקוח': visit['שם לקוח'],
    'שעה מתוכננת': time_(), 'מטרה': 'נוסף במהלך היום (ביקור לא מתוכנן)', 'נוצר ב': now_() };
  appendRows_(SH.PLAN, [row]);
  try { emailPlan_(plan.concat([row]), true, [String(row['מזהה לקוח'])]); } catch (e) { log_('מייל', 'נכשל: ' + e.message); }
}

// ===================== תנאי תשלום, חובות, לקוחות בירידה =====================

/** תנאי התשלום של לקוח: לקוח עסקי עם הסכם משלו — ההסכם שלו. אחרת — ברירת המחדל (שוטף+30) */
function termsFor_(c) {
  const own = String((c && c['תנאי תשלום']) || '').trim();
  if (c && String(c['לקוח עסקי']).trim() === 'כן' && own) return own;
  return setting_('תנאי תשלום ברירת מחדל') || 'שוטף+30';
}

/** תאריך תשלום לפי תנאים: "שוטף+30" = סוף החודש + 30 יום, "45 ימים" = היום + 45, "מזומן" = היום */
function dueDate_(terms, from) {
  const t = String(terms || '').replace(/\s/g, '');
  const d = new Date((from || today_()) + 'T12:00:00Z');
  if (/מזומן|^0$/.test(t)) return d.toISOString().slice(0, 10);
  const m = t.match(/שוטף\+?(\d+)/);
  if (m) { const eom = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + 1, 0, 12)); eom.setUTCDate(eom.getUTCDate() + Number(m[1])); return eom.toISOString().slice(0, 10); }
  const n = t.match(/(\d+)/);
  if (n) d.setUTCDate(d.getUTCDate() + Number(n[1]));
  return d.toISOString().slice(0, 10);
}

/** לכל לקוח: ממוצע חודשי (12 חודשים אחרונים חלקי 12), קנייה ב-30 יום, הזמנה אחרונה, האם בירידה */
function custInsights_(customers) {
  const today = today_();
  const t = new Date(today + 'T12:00:00Z').getTime();
  const daysAgo = d => Math.round((t - new Date(String(d).slice(0, 10) + 'T12:00:00Z').getTime()) / 86400000);
  const noOrderDays = Number(setting_('לקוח בירידה - ימים בלי הזמנה') || 30);
  const dropPct = Number(setting_('לקוח בירידה - ירידה מהממוצע (%)') || 30);
  const per = {};
  const add = (id, date, sum) => {
    if (!id || !date) return;
    const a = daysAgo(date); if (a < 0 || a > 365) return;
    const p = per[id] || (per[id] = { year: 0, last30: 0, orders: 0, lastOrder: '' });
    p.year += sum; p.orders++;
    if (a <= 30) p.last30 += sum;
    if (String(date) > p.lastOrder) p.lastOrder = String(date).slice(0, 10);
  };
  readTable_(SH.P_ORDERS).forEach(o => add(String(o['מזהה לקוח']), o['תאריך'], Number(o['סכום'] || 0)));
  // הזמנות מהאפליקציה שעוד לא נכנסו לפריוריטי
  readTable_(SH.ORDERS).filter(o => !o['מספר בפריוריטי']).forEach(o => add(String(o['מזהה לקוח']), o['תאריך'], Number(o['סכום משוער'] || 0)));
  const out = {};
  (customers || readTable_(SH.CUSTOMERS)).forEach(c => {
    const id = String(c['מזהה']); const p = per[id];
    const debt = Number(c['חוב פתוח'] || 0);
    const r = { terms: termsFor_(c), debt: debt > 0 ? Math.round(debt) : 0 };
    if (p) {
      r.avgMonthly = Math.round(p.year / 12); r.last30 = Math.round(p.last30); r.lastOrder = p.lastOrder; r.daysSince = daysAgo(p.lastOrder); r.orders = p.orders;
      const regular = p.orders >= 3; // לקוח קבוע: לפחות 3 הזמנות בשנה
      if (regular && r.daysSince > noOrderDays) r.alert = 'לא הזמין ' + r.daysSince + ' ימים';
      else if (regular && r.avgMonthly > 0 && r.last30 < r.avgMonthly * (1 - dropPct / 100)) r.alert = 'קנה ' + Math.round(r.last30 / r.avgMonthly * 100) + '% מהממוצע החודשי';
    }
    if (r.debt || p) out[id] = r;
  });
  return out;
}

/** תשלומים בתאריך שעוד לא סומנו "התקבל" */
function openPayments_() {
  const today = today_();
  return readTable_(SH.COLL).filter(r => r['אמצעי תשלום'] === 'תשלום בתאריך' && String(r['התקבל']).trim() !== 'כן').map(r => ({
    id: r['מזהה'], custId: r['מזהה לקוח'], cust: r['שם לקוח'], amount: Number(r['סכום'] || 0), payDate: r['תאריך תשלום'], date: r['תאריך'],
    overdue: r['תאריך תשלום'] < today
  })).sort((a, b) => String(a.payDate).localeCompare(String(b.payDate)));
}

/** סימון תשלום כ"התקבל" (מהלוח) */
function markPaid_(d) {
  const rows = readTable_(SH.COLL);
  const i = rows.findIndex(r => r['מזהה'] === d.id);
  if (i < 0) throw new Error('התשלום לא נמצא');
  updateRow_(SH.COLL, i, { 'התקבל': d.undo ? '' : 'כן', 'התקבל בתאריך': d.undo ? '' : today_() });
  return { ok: true };
}

/** חובות פתוחים מהגשר: מעדכן את עמודת "חוב פתוח" בלקוחות */
function applyDebts_(rows, final) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const m = {}; rows.forEach(r => { if (r && r.cust) m[String(r.cust)] = (m[String(r.cust)] || 0) + Number(r.amount || 0); });
    const custs = readTable_(SH.CUSTOMERS); const stamp = now_(); let n = 0;
    custs.forEach(c => {
      const id = String(c['מזהה']);
      if (m[id] !== undefined) { c['חוב פתוח'] = String(Math.round(m[id] * 100) / 100); c['חוב עודכן'] = stamp; n++; }
      else if (final && c['חוב פתוח'] !== '' && c['חוב פתוח'] !== undefined) { c['חוב פתוח'] = '0'; c['חוב עודכן'] = stamp; }
    });
    writeTable_(SH.CUSTOMERS, custs);
    return n;
  } finally { lock.releaseLock(); }
}

// ===================== גבייה =====================
const PAY_METHODS = ['כרטיס אשראי במקום', 'מזומן במקום', 'תשלום בתאריך', 'העברה בנקאית'];

/** סיווג תשלום: "שולם במקום" (אשראי, מזומן, או תשלום בתאריך עד X ימים קדימה) / "תשלום בתאריך" / העברה */
function classifyPayment_(method, payDate) {
  if (method === 'העברה בנקאית') return 'העברה (לפני אספקה)';
  if (method !== 'תשלום בתאריך') return 'שולם במקום';
  const days = Math.round((new Date(String(payDate).slice(0, 10) + 'T12:00:00Z') - new Date(today_() + 'T12:00:00Z')) / 86400000);
  const max = Number(setting_('ימים שנחשבים מזומן') || 3);
  return days <= max ? 'שולם במקום' : 'תשלום בתאריך';
}

/** בודק את הגבייה לפני ששומרים משהו (כדי שלא תישמר הזמנה בלי הגבייה שלה) */
function validCollection_(c) {
  const parts = ((c && c.parts) || []).filter(x => Number(x.amount) > 0 && PAY_METHODS.indexOf(x.method) > -1);
  parts.forEach(x => { if (x.method === 'תשלום בתאריך' && !/^\d{4}-\d\d-\d\d$/.test(String(x.date || ''))) throw new Error('בתשלום בתאריך צריך לבחור תאריך'); });
  return parts;
}

/** שומר את הגבייה מהביקור (שורה לכל אמצעי תשלום) */
function saveCollection_(c, v, orderId) {
  const parts = validCollection_(c);
  if (!parts.length) return null;
  const gid = uid_('G');
  const rows = parts.map(x => ({
    'מזהה': uid_('C'), 'מזהה גבייה': gid, 'תאריך': today_(), 'שעה': time_(), 'סוכן': setting_('שם הסוכן'),
    'מזהה לקוח': v['מזהה לקוח'], 'שם לקוח': v['שם לקוח'], 'מזהה ביקור': v['מזהה'], 'מזהה הזמנה': orderId || '',
    'אמצעי תשלום': x.method, 'סכום': Math.round(Number(x.amount) * 100) / 100,
    'תאריך תשלום': x.method === 'תשלום בתאריך' ? String(x.date) : today_(),
    'סיווג': classifyPayment_(x.method, x.date), 'הערות': (c.notes || '')
  }));
  appendRows_(SH.COLL, rows);
  return rows;
}

/** חוב פתוח של הלקוחות + כמה נגבה מכל אחד בתקופה */
function debts_(from, to) {
  const collected = {};
  readTable_(SH.COLL).filter(r => r['תאריך'] >= from && r['תאריך'] <= to).forEach(r => { collected[String(r['מזהה לקוח'])] = (collected[String(r['מזהה לקוח'])] || 0) + Number(r['סכום'] || 0); });
  let updated = '';
  const list = readTable_(SH.CUSTOMERS).map(c => {
    if (c['חוב עודכן'] > updated) updated = c['חוב עודכן'];
    return { id: c['מזהה'], name: c['שם'], debt: Math.round(Number(c['חוב פתוח'] || 0)), collected: Math.round(collected[String(c['מזהה'])] || 0), terms: termsFor_(c) };
  }).filter(x => x.debt > 0 || x.collected > 0).sort((a, b) => b.debt - a.debt);
  const total = list.reduce((a, x) => a + x.debt, 0);
  const collectedFromDebtors = list.filter(x => x.debt > 0).reduce((a, x) => a + x.collected, 0);
  return { total: total, count: list.filter(x => x.debt > 0).length, collectedFromDebtors: collectedFromDebtors, updated: updated, list: list.slice(0, 200) };
}

/** לקוחות בירידה — ללוח המעקב */
function decliningList_() {
  const custs = readTable_(SH.CUSTOMERS); const ins = custInsights_(custs);
  return custs.filter(c => ins[String(c['מזהה'])] && ins[String(c['מזהה'])].alert).map(c => Object.assign({ id: c['מזהה'], name: c['שם'], city: c['עיר'], group: c['קבוצת סוכן'] }, ins[String(c['מזהה'])]))
    .sort((a, b) => (b.avgMonthly || 0) - (a.avgMonthly || 0));
}

/** סיכום גבייה לטווח תאריכים — ללוח המעקב */
function collections_(from, to) {
  const rows = readTable_(SH.COLL).filter(r => r['תאריך'] >= from && r['תאריך'] <= to);
  const byG = {}, order = [];
  rows.forEach(r => {
    const g = r['מזהה גבייה'] || r['מזהה'];
    if (!byG[g]) { byG[g] = { id: g, date: r['תאריך'], time: r['שעה'], custId: r['מזהה לקוח'], cust: r['שם לקוח'], orderId: r['מזהה הזמנה'], notes: r['הערות'], total: 0, parts: [] }; order.push(g); }
    const amt = Number(r['סכום'] || 0);
    byG[g].total += amt;
    byG[g].parts.push({ method: r['אמצעי תשלום'], amount: amt, payDate: r['תאריך תשלום'], kind: r['סיווג'] });
  });
  const sum = (f) => Math.round(rows.filter(f).reduce((a, r) => a + Number(r['סכום'] || 0), 0));
  const byMethod = {}, byKind = {};
  rows.forEach(r => {
    byMethod[r['אמצעי תשלום']] = (byMethod[r['אמצעי תשלום']] || 0) + Number(r['סכום'] || 0);
    byKind[r['סיווג']] = (byKind[r['סיווג']] || 0) + Number(r['סכום'] || 0);
  });
  Object.keys(byMethod).forEach(k => byMethod[k] = Math.round(byMethod[k]));
  Object.keys(byKind).forEach(k => byKind[k] = Math.round(byKind[k]));
  const items = order.map(g => byG[g]).sort((a, b) => (b.date + b.time).localeCompare(a.date + a.time));
  items.forEach(i => i.total = Math.round(i.total * 100) / 100);
  return { count: items.length, total: sum(() => true), byMethod: byMethod, byKind: byKind, items: items };
}

function finishVisit_(d) {
  validCollection_(d.collection); // שגיאה כאן עוצרת לפני שנשמר משהו
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let order = null, collection = null;
  try {
    const visits = readTable_(SH.VISITS);
    const vi = visits.findIndex(v => v['מזהה'] === d.visitId);
    if (vi < 0) throw new Error('הביקור לא נמצא');
    const v = visits[vi];
    // הביקור כבר נסגר (שליחה חוזרת) — לא יוצרים הזמנה או גבייה פעם שנייה
    if (v['צק-אאוט'] || (v['תוצאה'] && v['תוצאה'] !== 'בביקור')) {
      const prev = v['מזהה הזמנה'] ? readTable_(SH.ORDERS).find(o => o['מזהה'] === v['מזהה הזמנה']) || null : null;
      return { order: prev, collection: null, duplicate: true };
    }

    if (d.order && d.order.lines && d.order.lines.length) {
      const lines = d.order.lines.filter(l => Number(l.qty) > 0);
      const units = lines.reduce((s, l) => s + Number(l.qty), 0);
      const est = lines.reduce((s, l) => s + Number(l.qty) * Number(l.price || 0), 0);
      const sum = d.order.amount !== undefined && d.order.amount !== '' ? Number(d.order.amount) : est;
      const custRow = readTable_(SH.CUSTOMERS).find(c => String(c['מזהה']) === String(v['מזהה לקוח'])) || {};
      order = {
        'מזהה': uid_('O'), 'תאריך': today_(), 'שעה': time_(), 'סוכן': setting_('שם הסוכן'),
        'מזהה לקוח': v['מזהה לקוח'], 'שם לקוח': v['שם לקוח'], 'אזור': custRow['אזור'] || '', 'מזהה ביקור': v['מזהה'],
        'שורות': lines.length, 'יחידות': units, 'סכום משוער': Math.round(sum),
        'הערות': d.order.notes || '', 'סטטוס פריוריטי': 'ממתין', 'מספר בפריוריטי': '', 'שגיאה': ''
      };
      appendRows_(SH.ORDERS, [order]);
      appendRows_(SH.LINES, lines.map(l => ({
        'מזהה הזמנה': order['מזהה'], 'תאריך': order['תאריך'], 'מזהה לקוח': order['מזהה לקוח'],
        'מקט': l.sku, 'דגם': l.model || '', 'תיאור': l.desc || '', 'מידה': l.size || '',
        'כמות': Number(l.qty), 'מחיר': Number(l.price || 0), 'סה"כ': Math.round(Number(l.qty) * Number(l.price || 0)),
        'מחיר מחירון': Number(l.listPrice || 0) || '', 'מחיר מוצע': Number(l.offer || 0) > 0 ? Number(l.offer) : ''
      })));
    }

    updateRow_(SH.VISITS, vi, {
      'צק-אאוט': now_(),
      'תוצאה': order ? 'הזמנה' : 'ללא הזמנה',
      'סטטוס מכירה': order ? 'התקבלה הזמנה' : (d.saleStatus || 'פתוח'),
      'סיבה': order ? '' : (d.reason || ''),
      'הערות': d.notes || '',
      'משימת המשך': d.task || '',
      'חזרה בתאריך': d.followUp || '',
      'מזהה הזמנה': order ? order['מזהה'] : '',
      'סכום הזמנה לפני מעמ': order ? order['סכום משוער'] : ''
    });
    // גבייה (עם הזמנה או בלי)
    collection = saveCollection_(d.collection, v, order ? order['מזהה'] : '');
  } finally { lock.releaseLock(); }

  if (order) {
    try {
      const cs = readTable_(SH.CUSTOMERS); const ci = cs.findIndex(c => String(c['מזהה']) === String(order['מזהה לקוח']));
      if (ci > -1 && cs[ci]['סוג לקוח'] === 'לקוח פוטנציאלי') updateRow_(SH.CUSTOMERS, ci, { 'סוג לקוח': 'לקוח חדש' });
    } catch (e) {}
    const res = sendOrderToPriority_(order['מזהה']);
    order['סטטוס פריוריטי'] = res.status;
    order['מספר בפריוריטי'] = res.number || '';
    order['שגיאה'] = res.error || '';
    try { emailOrder_(order, collection); } catch (e) { log_('מייל', 'מייל הזמנה נכשל: ' + e.message); }
  }
  return { order: order, collection: collection };
}

function addCustomer_(d) {
  if (!d.name) throw new Error('חסר שם לקוח');
  if (d.id) { const dup = readTable_(SH.CUSTOMERS).find(c => String(c['מזהה']) === String(d.id)); if (dup) return dup; }
  const c = {
    'מזהה': d.id || uid_('NEW'), 'שם': d.name, 'סוג עסק': d.type || '', 'סוג לקוח': d.stage || 'לקוח פוטנציאלי', 'אזור': d.region || '', 'עיר': d.city || '',
    'כתובת': d.address || '', 'טלפון': d.phone || '', 'איש קשר': d.contact || '', 'תפקיד איש קשר': d.role || '', 'דוא"ל': d.email || '',
    'סטטוס': 'חדש - לפתוח בפריוריטי', 'lat': d.lat || '', 'lng': d.lng || '', 'הערות': d.notes || '',
    'לקוח עסקי': d.business ? 'כן' : '', 'תנאי תשלום': d.business ? (d.terms || '') : ''
  };
  appendRows_(SH.CUSTOMERS, [c]);
  log_('לקוח חדש', d.name);
  return c;
}

// ===================== לוח מעקב לבעלים =====================

function dashboard_(d) {
  const from = d.from || today_();
  const to = d.to || today_();
  const days = Math.round((parseDate_(to) - parseDate_(from)) / 86400000) + 1;
  const prevTo = fmtDate_(new Date(parseDate_(from).getTime() - 86400000));
  const prevFrom = fmtDate_(new Date(parseDate_(from).getTime() - days * 86400000));

  const allVisits = readTable_(SH.VISITS);
  const everyOrder = readTable_(SH.ORDERS);
  const allOrders = everyOrder.filter(o => o['מקור'] !== 'פורטל'); // הזמנות של אפי (בלי הפורטל)
  const allLines = readTable_(SH.LINES);
  const allPlan = readTable_(SH.PLAN);
  const customers = readTable_(SH.CUSTOMERS);
  const custById = {};
  customers.forEach(c => custById[String(c['מזהה'])] = c);

  const inR = (r, a, b) => r['תאריך'] >= a && r['תאריך'] <= b;
  const kpis = (a, b) => {
    const vs = allVisits.filter(r => inR(r, a, b));
    const os = allOrders.filter(r => inR(r, a, b));
    const ps = allPlan.filter(r => inR(r, a, b));
    const visitedPlanned = ps.filter(p => vs.some(v => v['תאריך'] === p['תאריך'] && String(v['מזהה לקוח']) === String(p['מזהה לקוח']))).length;
    const withOrder = vs.filter(v => v['תוצאה'] === 'הזמנה').length;
    const meetings = vs.filter(v => PHYSICAL_TYPES.indexOf(v['סוג פעילות'] || 'ביקור לקוח') > -1 || v['סוג פעילות'] === 'פגישה מקוונת').length;
    const units = os.reduce((s, o) => s + Number(o['יחידות'] || 0), 0);
    const sum = os.reduce((s, o) => s + Number(o['סכום משוער'] || 0), 0);
    const workDays = {};
    vs.forEach(v => workDays[v['תאריך']] = 1);
    const nWork = Object.keys(workDays).length;
    return {
      visits: vs.length, meetings: meetings, orders: os.length, units: units, sum: sum, avgOrderSum: os.length ? Math.round(sum / os.length) : 0,
      conversion: vs.length ? Math.round(withOrder / vs.length * 100) : 0,
      planned: ps.length, planAdherence: ps.length ? Math.round(visitedPlanned / ps.length * 100) : 0,
      unplanned: vs.filter(v => v['מתוכנן'] !== 'כן').length,
      avgUnitsPerOrder: os.length ? Math.round(units / os.length) : 0,
      visitsPerDay: nWork ? Math.round(vs.length / nWork * 10) / 10 : 0,
      workDays: nWork,
      newCustomers: customers.filter(c => String(c['מזהה']).indexOf('NEW') === 0).filter(c => {
        const firstV = allVisits.filter(v => String(v['מזהה לקוח']) === String(c['מזהה'])).map(v => v['תאריך']).sort()[0];
        return firstV && firstV >= a && firstV <= b;
      }).length
    };
  };

  const visits = allVisits.filter(r => inR(r, from, to));
  const orders = allOrders.filter(r => inR(r, from, to));
  const lines = allLines.filter(r => inR(r, from, to));
  const plan = allPlan.filter(r => inR(r, from, to));

  // סדרה יומית
  const series = [];
  for (let i = 0; i < days && i < 400; i++) {
    const day = fmtDate_(new Date(parseDate_(from).getTime() + i * 86400000));
    series.push({
      date: day,
      visits: visits.filter(v => v['תאריך'] === day).length,
      orders: orders.filter(o => o['תאריך'] === day).length,
      units: orders.filter(o => o['תאריך'] === day).reduce((s, o) => s + Number(o['יחידות'] || 0), 0)
    });
  }

  const groupSum = (rows, keyFn, valFn) => {
    const m = {};
    rows.forEach(r => { const k = keyFn(r); if (!k) return; m[k] = (m[k] || 0) + valFn(r); });
    return Object.keys(m).map(k => ({ name: k, value: m[k] })).sort((a, b) => b.value - a.value);
  };

  const topCustomers = groupSum(orders, o => o['שם לקוח'], o => Number(o['יחידות'] || 0)).slice(0, 10);
  const topProducts = groupSum(lines, l => l['דגם'] || l['תיאור'] || l['מקט'], l => Number(l['כמות'] || 0)).slice(0, 10);
  const topSizes = groupSum(lines, l => l['מידה'], l => Number(l['כמות'] || 0)).slice(0, 12);
  const reasons = groupSum(visits.filter(v => v['תוצאה'] === 'ללא הזמנה'), v => v['סיבה'] || 'לא צוין', () => 1);
  const byType = groupSum(visits, v => (custById[String(v['מזהה לקוח'])] || {})['סוג עסק'] || 'לא מסווג', () => 1);
  const byActivity = groupSum(visits, v => v['סוג פעילות'] || 'ביקור לקוח', () => 1);
  // לפי אזור: פעילויות + סכום הזמנות (כמו בטבלת הבקרה באקסל)
  const regionOf = id => (custById[String(id)] || {})['אזור'] || 'לא הוגדר';
  const regions = REGIONS.concat(['לא הוגדר']).map(r => ({
    name: r,
    activities: visits.filter(v => regionOf(v['מזהה לקוח']) === r).length,
    orders: orders.filter(o => (o['אזור'] || regionOf(o['מזהה לקוח'])) === r).length,
    sum: orders.filter(o => (o['אזור'] || regionOf(o['מזהה לקוח'])) === r).reduce((s, o) => s + Number(o['סכום משוער'] || 0), 0)
  })).filter(r => r.activities || r.sum || r.name !== 'לא הוגדר');
  // צנרת מכירות — הסטטוס האחרון של כל לקוח (בלי תלות בטווח)
  const pipeline = pipeline_(allVisits);
  const followUps = openFollowUps_(allVisits, customers);

  // לקוחות שלא ביקרנו אצלם הרבה זמן
  const lastVisit = {};
  allVisits.forEach(v => { const id = String(v['מזהה לקוח']); if (!lastVisit[id] || v['תאריך'] > lastVisit[id]) lastVisit[id] = v['תאריך']; });
  const lastOrder = {};
  allOrders.forEach(o => { const id = String(o['מזהה לקוח']); if (!lastOrder[id] || o['תאריך'] > lastOrder[id]) lastOrder[id] = o['תאריך']; });
  const todayD = parseDate_(today_());
  const neglected = customers
    .filter(c => c['מזהה'] && String(c['סטטוס']).indexOf('לא פעיל') < 0)
    .map(c => {
      const lv = lastVisit[String(c['מזהה'])];
      return { id: c['מזהה'], name: c['שם'], city: c['עיר'], type: c['סוג עסק'], region: c['אזור'], lastVisit: lv || '', lastOrder: lastOrder[String(c['מזהה'])] || '',
        daysSince: lv ? Math.round((todayD - parseDate_(lv)) / 86400000) : 9999 };
    })
    .filter(c => c.daysSince >= 30)
    .sort((a, b) => b.daysSince - a.daysSince)
    .slice(0, 40);

  // תוכנית מול ביצוע — לפי ימים
  const planVsActual = [];
  const daysWithData = {};
  plan.forEach(p => daysWithData[p['תאריך']] = 1);
  visits.forEach(v => daysWithData[v['תאריך']] = 1);
  Object.keys(daysWithData).sort().reverse().slice(0, 14).forEach(day => {
    const dp = plan.filter(p => p['תאריך'] === day).sort((a, b) => Number(a['סדר']) - Number(b['סדר']));
    const dv = visits.filter(v => v['תאריך'] === day);
    const rows = dp.map(p => {
      const v = dv.find(x => String(x['מזהה לקוח']) === String(p['מזהה לקוח']));
      return { cust: p['שם לקוח'], plannedTime: p['שעה מתוכננת'], purpose: p['מטרה'], planned: true, type: v ? v['סוג פעילות'] : '', status: v ? v['סטטוס מכירה'] : '',
        checkIn: v ? String(v['צק-אין']).slice(11, 16) : '', result: v ? v['תוצאה'] : 'לא בוצע', reason: v ? v['סיבה'] : '',
        distance: v ? v['מרחק מהלקוח (מ)'] : '', lat: v ? v.lat : '', lng: v ? v.lng : '', orderId: v ? v['מזהה הזמנה'] : '' };
    });
    dv.filter(v => !dp.some(p => String(p['מזהה לקוח']) === String(v['מזהה לקוח']))).forEach(v => {
      rows.push({ cust: v['שם לקוח'], plannedTime: '', purpose: 'לא מתוכנן', planned: false, type: v['סוג פעילות'], status: v['סטטוס מכירה'],
        checkIn: String(v['צק-אין']).slice(11, 16), result: v['תוצאה'], reason: v['סיבה'],
        distance: v['מרחק מהלקוח (מ)'], lat: v.lat, lng: v.lng, orderId: v['מזהה הזמנה'] });
    });
    planVsActual.push({ date: day, rows: rows });
  });

  const linesByOrder = {};
  lines.forEach(l => { (linesByOrder[l['מזהה הזמנה']] = linesByOrder[l['מזהה הזמנה']] || []).push(l); });
  const orderList = orders.slice().sort((a, b) => (b['תאריך'] + b['שעה']).localeCompare(a['תאריך'] + a['שעה'])).slice(0, 100)
    .map(o => Object.assign({}, o, { lines: linesByOrder[o['מזהה']] || [] }));

  // מיקום — מסלול של היום האחרון בטווח + הדיווח האחרון
  const allPings = readTable_(SH.PINGS);
  const lastPing = allPings.filter(p => p.lat).pop() || null;
  const routeDay = to;
  const route = {
    date: routeDay,
    pings: allPings.filter(p => p['תאריך'] === routeDay),
    visits: allVisits.filter(v => v['תאריך'] === routeDay && v.lat).map(v => ({ name: v['שם לקוח'], time: String(v['צק-אין']).slice(11, 16), result: v['תוצאה'], lat: v.lat, lng: v.lng }))
  };
  if (lastPing) lastPing.minutesAgo = minutesSince_(lastPing['זמן']);

  let health = null;
  try { health = health_(); } catch (e) { log_('שגיאה', 'health: ' + e.message); }
  let groupsData = null;
  try { groupsData = agentGroups_(from, to); } catch (e) { log_('שגיאה', 'agentGroups: ' + e.message); }

  return {
    health: health,
    agentGroups: groupsData,
    lastPing: lastPing, route: route,
    from: from, to: to, prevFrom: prevFrom, prevTo: prevTo,
    kpi: kpis(from, to), prev: kpis(prevFrom, prevTo),
    series: series, topCustomers: topCustomers, topProducts: topProducts, topSizes: topSizes,
    reasons: reasons, byType: byType, byActivity: byActivity, regions: regions, pipeline: pipeline, followUps: followUps, neglected: neglected, planVsActual: planVsActual, orders: orderList,
    suspiciousMeters: Number(setting_('מרחק חשוד (מטר)') || 300),
    priorityOn: isPriorityOn_(),
    collections: collections_(from, to),
    portal: (() => {
      const po = everyOrder.filter(o => o['מקור'] === 'פורטל' && inR(o, from, to));
      const pp = everyOrder.filter(o => o['מקור'] === 'פורטל' && inR(o, prevFrom, prevTo));
      const ls = allLines; const cu = {}; po.forEach(o => cu[String(o['מזהה לקוח'])] = 1);
      return { count: po.length, prevCount: pp.length, sum: Math.round(po.reduce((a, o) => a + Number(o['סכום משוער'] || 0), 0)), units: po.reduce((a, o) => a + Number(o['יחידות'] || 0), 0), customers: Object.keys(cu).length,
        users: readTable_(SH.PORTAL).filter(u => String(u['פעיל']).trim() === 'כן').length,
        orders: po.sort((a, b) => (b['תאריך'] + b['שעה']).localeCompare(a['תאריך'] + a['שעה'])).slice(0, 50).map(o => Object.assign({}, o, { lines: ls.filter(l => l['מזהה הזמנה'] === o['מזהה']) })) };
    })(),
    debts: debts_(from, to),
    payments: openPayments_(),
    declining: decliningList_(),
    hot: salesHotList_(7),
    prevCollections: (c => ({ count: c.count, total: c.total }))(collections_(prevFrom, prevTo))
  };
}

/** הסטטוס האחרון של כל לקוח — כמה הצעות מחיר פתוחות, כמה במשא ומתן וכו' */
function pipeline_(visits) {
  const last = latestPerCustomer_(visits);
  const counts = {};
  SALE_STATUSES.forEach(s => counts[s] = 0);
  const open = [];
  Object.keys(last).forEach(id => {
    const v = last[id]; const st = v['סטטוס מכירה'] || (v['תוצאה'] === 'הזמנה' ? 'התקבלה הזמנה' : '');
    if (!st) return;
    counts[st] = (counts[st] || 0) + 1;
    if (st === 'נשלחה הצעת מחיר' || st === 'במשא ומתן' || st === 'פתוח') open.push({ cust: v['שם לקוח'], status: st, date: v['תאריך'], task: v['משימת המשך'], followUp: v['חזרה בתאריך'] });
  });
  open.sort((a, b) => String(b.date).localeCompare(String(a.date)));
  return { counts: counts, open: open.slice(0, 50) };
}

/** משימות המשך פתוחות: הפעילות האחרונה של הלקוח, עם תאריך מעקב, ולא נסגרה */
function openFollowUps_(visits, customers) {
  const last = latestPerCustomer_(visits);
  const today = today_();
  const cmap = {};
  (customers || []).forEach(c => cmap[String(c['מזהה'])] = c);
  return Object.keys(last).map(id => last[id])
    .filter(v => v['חזרה בתאריך'] && CLOSED_STATUSES.indexOf(v['סטטוס מכירה']) < 0)
    .map(v => ({ custId: v['מזהה לקוח'], cust: v['שם לקוח'], date: v['חזרה בתאריך'], task: v['משימת המשך'] || '', status: v['סטטוס מכירה'] || '',
      overdue: v['חזרה בתאריך'] < today, today: v['חזרה בתאריך'] === today, phone: (cmap[String(v['מזהה לקוח'])] || {})['טלפון'] || '' }))
    .sort((a, b) => a.date.localeCompare(b.date));
}

function latestPerCustomer_(visits) {
  const last = {};
  visits.filter(v => v['תוצאה'] !== 'בביקור').forEach(v => {
    const id = String(v['מזהה לקוח']); const k = String(v['צק-אין'] || v['תאריך']);
    if (!last[id] || k >= String(last[id]['צק-אין'] || last[id]['תאריך'])) last[id] = v;
  });
  return last;
}

// ===================== פריוריטי =====================

function viaBridge_() {
  return String(setting_('פריוריטי - חיבור דרך') || 'גשר').trim() !== 'ישיר';
}

function isPriorityOn_() {
  return String(setting_('פריוריטי - פעיל')).trim() === 'כן';
}

function priorityBase_() {
  const url = String(setting_('פריוריטי - כתובת שרת')).replace(/\/+$/, '');
  const ini = setting_('פריוריטי - קובץ tabula') || 'tabula.ini';
  const company = setting_('פריוריטי - חברה');
  if (!url || !company) throw new Error('חסרים פרטי חיבור לפריוריטי בלשונית ההגדרות');
  return url + '/odata/Priority/' + ini + '/' + company + '/';
}

/** הרשאה לפריוריטי: Personal Access Token (מומלץ) או משתמש+סיסמה */
function priorityAuth_() {
  const props = PropertiesService.getScriptProperties();
  const fromSheet = String(setting_('פריוריטי - טוקן') || '').trim();
  if (fromSheet) {
    // מעבירים את הטוקן מהגיליון למקום מאובטח ומוחקים אותו מהגיליון
    props.setProperty('PRIORITY_TOKEN', fromSheet);
    setSetting_('פריוריטי - טוקן', '');
    log_('פריוריטי', 'הטוקן נשמר במקום מאובטח ונמחק מהגיליון');
  }
  const token = props.getProperty('PRIORITY_TOKEN');
  if (token) return 'Basic ' + Utilities.base64Encode(token + ':PAT', Utilities.Charset.UTF_8);
  const user = setting_('פריוריטי - משתמש');
  const pass = props.getProperty('PRIORITY_PASSWORD') || '';
  if (!user) throw new Error('חסר Token לפריוריטי (בהגדרות: פריוריטי - טוקן)');
  return 'Basic ' + Utilities.base64Encode(user + ':' + pass, Utilities.Charset.UTF_8);
}

function priorityFetch_(method, path, body) {
  const opts = {
    method: method,
    contentType: 'application/json',
    headers: { Authorization: priorityAuth_(), Accept: 'application/json' },
    muteHttpExceptions: true
  };
  if (body) opts.payload = JSON.stringify(body);
  const res = UrlFetchApp.fetch(priorityBase_() + path, opts);
  const code = res.getResponseCode();
  const text = res.getContentText();
  if (code >= 300) {
    let msg = text;
    try { const j = JSON.parse(text); msg = (j.error && j.error.message) || (j.FORM && JSON.stringify(j.FORM)) || text; } catch (e) {}
    throw new Error('פריוריטי ' + code + ': ' + String(msg).slice(0, 300));
  }
  return text ? JSON.parse(text) : {};
}

/** בונה את גוף ההזמנה לפריוריטי. מחזיר { body } או { error } */
function buildPriorityOrder_(o) {
  const custs = readTable_(SH.CUSTOMERS);
  let cust = custs.find(c => String(c['מזהה']) === String(o['מזהה לקוח']));
  // לקוח שנפתח בשטח: אם המשרד כבר פתח אותו בפריוריטי (שורה עם אותו שם וקוד אמיתי) — מקשרים את ההזמנה לקוד החדש
  if ((!cust || String(cust['סטטוס']).indexOf('חדש') === 0) && String(o['מזהה לקוח']).indexOf('NEW') === 0) {
    const name = String((cust && cust['שם']) || o['שם לקוח'] || '').trim();
    const real = name && custs.find(c => String(c['מזהה']).indexOf('NEW') !== 0 && String(c['שם']).trim() === name && String(c['סטטוס']).indexOf('חדש') !== 0);
    if (real) { markOrder_(o['מזהה'], { 'מזהה לקוח': real['מזהה'] }); o['מזהה לקוח'] = real['מזהה']; cust = real; }
    else return { wait: 'ממתין לפתיחת לקוח' };
  }
  if (cust && String(cust['סטטוס']).indexOf('חדש') === 0) return { wait: 'ממתין לפתיחת לקוח' };
  const lines = readTable_(SH.LINES).filter(l => l['מזהה הזמנה'] === o['מזהה']);
  if (!lines.length) return { error: 'אין שורות בהזמנה' };
  const F = PRIORITY_FIELDS;
  const body = {};
  body[F.orderCust] = String(o['מזהה לקוח']);
  body[F.orderDetails] = (setting_('פריוריטי - הערה בהזמנה') + (o['הערות'] ? ' | ' + o['הערות'] : '')).slice(0, 48);
  // מזהה ההזמנה מהאפליקציה בשדה אסמכתא — כדי שאפשר יהיה לזהות בפריוריטי הזמנה שכבר נקלטה
  const refField = String(setting_('פריוריטי - שדה אסמכתא') || '').trim();
  if (refField) body[refField] = String(o['מזהה']);
  body[F.orderItemsSub] = lines.map(l => {
    const r = {}; r[F.itemPart] = String(l['מקט']); r[F.itemQty] = Number(l['כמות']);
    // מחיר שאפי הציע ללקוח — נשלח לפריוריטי במקום המחירון. בלי מחיר מוצע, פריוריטי מחשב לפי מחירון הלקוח
    if (Number(l['מחיר מוצע']) > 0) r[F.itemPrice] = Number(l['מחיר מוצע']);
    return r;
  });
  return { body: body };
}

/** "שלח שוב" מהלוח: מחזירים ל"ממתין" רק הזמנה שעוד לא נכנסה לפריוריטי */
function resetOrderForResend_(orderId) {
  const orders = readTable_(SH.ORDERS);
  const oi = orders.findIndex(o => o['מזהה'] === orderId);
  if (oi > -1 && !orders[oi]['מספר בפריוריטי']) updateRow_(SH.ORDERS, oi, { 'סטטוס פריוריטי': 'ממתין' });
}

function markOrder_(orderId, patch) {
  const orders = readTable_(SH.ORDERS);
  const oi = orders.findIndex(o => o['מזהה'] === orderId);
  if (oi > -1) updateRow_(SH.ORDERS, oi, patch);
}

/** שולח הזמנה מהגיליון לפריוריטי ומעדכן סטטוס (במצב גשר — מסמן "ממתין" והגשר שולח) */
function sendOrderToPriority_(orderId) {
  const orders = readTable_(SH.ORDERS);
  const oi = orders.findIndex(o => o['מזהה'] === orderId);
  if (oi < 0) throw new Error('הזמנה לא נמצאה');
  const o = orders[oi];
  if (o['מספר בפריוריטי']) return { status: 'נשלח', number: o['מספר בפריוריטי'] };
  if (!isPriorityOn_()) {
    updateRow_(SH.ORDERS, oi, { 'סטטוס פריוריטי': 'לא נשלח - החיבור כבוי' });
    return { status: 'לא נשלח - החיבור כבוי' };
  }
  if (viaBridge_()) {
    updateRow_(SH.ORDERS, oi, { 'סטטוס פריוריטי': 'ממתין', 'שגיאה': '' });
    return { status: 'ממתין' };
  }
  const b = buildPriorityOrder_(o);
  if (b.wait) {
    updateRow_(SH.ORDERS, oi, { 'סטטוס פריוריטי': b.wait, 'שגיאה': 'הלקוח עוד לא נפתח בפריוריטי — ההזמנה תישלח לבד אחרי שהמשרד יפתח אותו' });
    return { status: b.wait };
  }
  if (b.error) {
    updateRow_(SH.ORDERS, oi, { 'סטטוס פריוריטי': 'נכשל', 'שגיאה': b.error });
    if (o['סטטוס פריוריטי'] !== 'נכשל') notifyOrderFailed_(o, b.error); // לא שולחים שוב בכל ניסיון חוזר
    return { status: 'נכשל', error: b.error };
  }
  try {
    const res = priorityFetch_('post', PRIORITY_FIELDS.ordersForm, b.body);
    const num = res[PRIORITY_FIELDS.orderNumber] || '';
    updateRow_(SH.ORDERS, oi, { 'סטטוס פריוריטי': 'נשלח', 'מספר בפריוריטי': num, 'שגיאה': '' });
    log_('פריוריטי', 'הזמנה ' + orderId + ' → ' + num);
    onOrderAccepted_(orderId, num);
    return { status: 'נשלח', number: num };
  } catch (e) {
    updateRow_(SH.ORDERS, oi, { 'סטטוס פריוריטי': 'נכשל', 'שגיאה': e.message });
    log_('פריוריטי', 'נכשל ' + orderId + ': ' + e.message);
    if (o['סטטוס פריוריטי'] !== 'נכשל') notifyOrderFailed_(o, e.message);
    return { status: 'נכשל', error: e.message };
  }
}

/** ניסיון חוזר אוטומטי (רץ כל שעה) להזמנות שנכשלו או ממתינות */
function retryPendingOrders() {
  if (!isPriorityOn_() || viaBridge_()) return;
  readTable_(SH.ORDERS)
    .filter(o => !o['מספר בפריוריטי'] && (o['סטטוס פריוריטי'] === 'ממתין' || o['סטטוס פריוריטי'] === 'נכשל' || o['סטטוס פריוריטי'] === 'לא נשלח - החיבור כבוי' || o['סטטוס פריוריטי'] === 'ממתין לפתיחת לקוח'))
    .forEach(o => { try { sendOrderToPriority_(o['מזהה']); } catch (e) {} });
}

/** מושך לקוחות ומוצרים מפריוריטי לגיליון (לא מוחק עמודות שמילאתם ידנית) */
function syncFromPriority() {
  if (viaBridge_()) {
    PropertiesService.getScriptProperties().setProperty('BRIDGE_FULL', '1');
    return { queued: true, customers: 0, products: 0, message: 'הבקשה נשלחה לגשר — המשיכה תתבצע תוך 15 דקות' };
  }
  const F = PRIORITY_FIELDS;
  const custFilter = '(' + agentCodes_().map(a => F.custAgent + " eq '" + a + "'").join(' or ') + ") and STATDES eq 'פעיל'";
  const out = {};
  out.customers = applyPriorityCustomers_(fetchAll_(F.customersForm, F.custSelect, custFilter));
  out.products = applyPriorityParts_(fetchAll_(F.partsForm, F.partSelect));
  try { out.orders = syncPriorityOrders().fetched; } catch (e) { out.ordersError = e.message; }
  log_('סנכרון', JSON.stringify(out));
  return out;
}

/** מעדכן את לשונית הלקוחות לפי רשימה מפריוריטי */
function applyPriorityCustomers_(custs) {
  const F = PRIORITY_FIELDS;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const existing = readTable_(SH.CUSTOMERS);
    const byId = {};
    existing.forEach((c, i) => byId[String(c['מזהה'])] = i);
    custs.forEach(c => {
      if (!c || !c.CUSTNAME) return;
      const row = { 'מזהה': c.CUSTNAME, 'שם': c.CUSTDES || '', 'טלפון': c.PHONE || '', 'כתובת': c.ADDRESS || '', 'עיר': c.STATE || '', 'קבוצת סוכן': c[F.custAgent] || '' };
      // מיקום מפריוריטי (GPSX/GPSY) — מזהים מה קו רוחב ומה קו אורך לפי הטווח בישראל
      const gx = Number(c.GPSX), gy = Number(c.GPSY);
      const isLat = v => v > 29 && v < 33.6, isLng = v => v > 34 && v < 36;
      if (isLat(gx) && isLng(gy)) { row.lat = String(gx); row.lng = String(gy); }
      else if (isLat(gy) && isLng(gx)) { row.lat = String(gy); row.lng = String(gx); }
      const i = byId[String(c.CUSTNAME)];
      if (i === undefined) { row['סטטוס'] = 'קבוע'; row['סוג לקוח'] = 'לקוח קיים'; byId[String(c.CUSTNAME)] = existing.length; existing.push(row); }
      else Object.keys(row).forEach(k => { if (row[k] !== '' || k === 'קבוצת סוכן') existing[i][k] = row[k]; });
    });
    writeTable_(SH.CUSTOMERS, existing);
  } finally { lock.releaseLock(); }
  return custs.length;
}

// מידות מוכרות — לזיהוי המידה מתוך המק"ט או התיאור
const SIZE_RE_ = /^(XXS|XS|S|M|L|XL|XXL|XXXL|[2-6]XL|[2-6]X|ONE ?SIZE|OS|\d{2}(\.5)?|\d{2}\/\d{2})$/i;

/** הופך פריט מפריוריטי לשורה בלשונית המוצרים: דגם, מידה, קטגוריה, מחיר */
function partFromPriority_(p) {
  const sku = String(p.PARTNAME).trim();
  const desc = String(p.PARTDES || '').trim();
  let size = '', model = desc;
  // מידה בסוף המק"ט: CG200-XL / CG200_44 / CG200.L
  const m1 = sku.match(/[-_./ ]([A-Za-z0-9/.]{1,7})$/);
  if (m1 && SIZE_RE_.test(m1[1])) size = m1[1].toUpperCase();
  // מידה בסוף התיאור: "מכנס דגמח XL" / "מכנס דגמח מידה 44"
  const m2 = desc.match(/^(.*?)[\s,\-–]+(?:מידה[\s:]*)?([A-Za-z0-9/.]{1,7})$/);
  if (m2 && SIZE_RE_.test(m2[2])) { model = m2[1].trim(); if (!size) size = m2[2].toUpperCase(); }
  const price = [p.BASEPLPRICE, p.PRICE, p.SELLPRICE].map(Number).find(v => v > 0) || '';
  const cat = p.FAMILYDES || p.FAMILYNAME || p.TYPEDES || '';
  const active = p.STATDES === undefined || p.STATDES === null || String(p.STATDES).indexOf('פעיל') === 0 ? 'כן' : 'לא';
  return { 'מקט': sku, 'דגם': model || desc || sku, 'תיאור': desc, 'מידה': size, 'קטגוריה': String(cat), 'מחיר': price === '' ? '' : String(price), 'פעיל': active };
}

/** מעדכן את לשונית המוצרים לפי רשימה מפריוריטי. דגם/מידה/קטגוריה שתיקנתם ידנית — נשמרים */
function applyPriorityParts_(parts) {
  const props = PropertiesService.getScriptProperties();
  if (parts.length && !props.getProperty('PART_FIELDS_LOGGED')) {
    // פעם ראשונה: רושמים ביומן אילו שדות יש לפריט בפריוריטי, כדי לכוון את הזיהוי
    log_('פריוריטי', 'שדות פריט: ' + Object.keys(parts[0]).join(', ').slice(0, 450));
    log_('פריוריטי', 'דוגמה: ' + JSON.stringify(parts[0]).slice(0, 450));
    props.setProperty('PART_FIELDS_LOGGED', '1');
  }
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const existingP = readTable_(SH.PRODUCTS).filter(p => String(p['מקט']).indexOf('DEMO-') !== 0);
    const byP = {};
    existingP.forEach((p, i) => byP[String(p['מקט'])] = i);
    parts.forEach(p => {
      if (!p || !p.PARTNAME) return;
      const row = partFromPriority_(p);
      const i = byP[row['מקט']];
      if (i === undefined) { byP[row['מקט']] = existingP.length; existingP.push(row); return; }
      const e = existingP[i];
      ['תיאור', 'מחיר', 'פעיל'].forEach(k => { if (row[k] !== '') e[k] = row[k]; });
      ['דגם', 'מידה', 'קטגוריה'].forEach(k => { if (!e[k] && row[k]) e[k] = row[k]; });
    });
    writeTable_(SH.PRODUCTS, existingP);
  } finally { lock.releaseLock(); }
  return parts.length;
}

/** קודי הסוכן של אפי (מההגדרות) */
function agentCodes_() {
  return String(setting_('פריוריטי - קודי סוכן') || '10,20').split(',').map(x => x.trim()).filter(Boolean);
}

/**
 * מושך מפריוריטי את כל ההזמנות של סוכני אפי (10 ו-20), כולל שורות.
 * בפעם הראשונה — מתאריך ההיסטוריה שבהגדרות. אחר כך — רק מה שהשתנה מאז המשיכה האחרונה (פחות 7 ימים, ליתר ביטחון).
 */
function syncPriorityOrders() {
  const F = PRIORITY_FIELDS;
  const last = setting_('פריוריטי - משיכה אחרונה');
  let since = last ? fmtDate_(new Date(parseDate_(last.slice(0, 10)).getTime() - 7 * 86400000)) : (setting_('פריוריטי - היסטוריה מתאריך') || '2024-01-01');
  const agents = agentCodes_();
  const agentFilter = '(' + agents.map(a => F.orderAgent + " eq '" + a + "'").join(' or ') + ')';
  const filter = agentFilter + ' and ' + F.orderDate + ' ge ' + since + 'T00:00:00+02:00';
  const select = [F.orderNumber, F.orderDate, F.orderAgent, F.orderCust, F.orderCustName, F.orderTotal, F.orderStatus].join(',');
  const expand = F.orderItemsSub + '($select=' + [F.itemPart, F.itemDesc, F.itemQty, F.itemPrice].join(',') + ')';

  let all = [], skip = 0;
  while (skip < 50000) {
    const res = priorityFetch_('get', F.ordersForm + '?$filter=' + encodeURIComponent(filter) + '&$select=' + select + '&$expand=' + encodeURIComponent(expand) + '&$top=200&$skip=' + skip);
    const v = res.value || [];
    all = all.concat(v);
    if (v.length < 200) break;
    skip += 200;
  }

  ingestPriorityOrders_(all);
  setSetting_('פריוריטי - משיכה אחרונה', now_());
  log_('פריוריטי', 'נמשכו ' + all.length + ' הזמנות מאז ' + since);
  return { fetched: all.length, since: since };
}

/** שומר הזמנות מפריוריטי (מחליף הזמנות שכבר קיימות באותו מספר). כתיבה בפעולה אחת — מהיר גם לאלפי שורות */
function ingestPriorityOrders_(all) {
  const F = PRIORITY_FIELDS;
  const fromApp = {};
  readTable_(SH.ORDERS).forEach(o => { if (o['מספר בפריוריטי']) fromApp[String(o['מספר בפריוריטי'])] = 1; });
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const nums = {};
    all.forEach(o => nums[String(o[F.orderNumber])] = 1);
    const keepO = readTable_(SH.P_ORDERS).filter(r => !nums[String(r['מספר הזמנה'])]);
    const keepL = readTable_(SH.P_LINES).filter(r => !nums[String(r['מספר הזמנה'])]);
    const stamp = now_();
    all.forEach(o => {
      const num = String(o[F.orderNumber]);
      const date = String(o[F.orderDate] || '').slice(0, 10);
      const agent = String(o[F.orderAgent] || '');
      keepO.push({ 'מספר הזמנה': num, 'תאריך': date, 'קוד סוכן': agent, 'מזהה לקוח': o[F.orderCust], 'שם לקוח': o[F.orderCustName] || '',
        'סכום': Math.round(Number(o[F.orderTotal] || 0)), 'סטטוס': o[F.orderStatus] || '', 'מקור': fromApp[num] ? 'אפליקציה' : 'פריוריטי', 'עודכן': stamp });
      (o[F.orderItemsSub] || []).forEach(l => {
        const q = Number(l[F.itemQty] || 0), pr = Number(l[F.itemPrice] || 0);
        keepL.push({ 'מספר הזמנה': num, 'תאריך': date, 'קוד סוכן': agent, 'מזהה לקוח': o[F.orderCust], 'מקט': l[F.itemPart], 'תיאור': l[F.itemDesc] || '',
          'כמות': q, 'מחיר': pr, 'סה"כ': Math.round(q * pr) });
      });
    });
    writeTable_(SH.P_ORDERS, keepO);
    writeTable_(SH.P_LINES, keepL);
  } finally { lock.releaseLock(); }
  try { notifyStageChanges_(all); } catch (e) { log_('מייל', 'עדכוני שלב ללקוחות נכשלו: ' + e.message); }
  return all.length;
}

/** משיכה לילית אוטומטית */
function nightlyPrioritySync() {
  if (viaBridge_()) return; // במצב גשר — הגשר מושך בעצמו כל לילה
  try { syncFromPriority(); } catch (e) { log_('פריוריטי', 'משיכה לילית נכשלה: ' + e.message); }
}

// ===================== פורטל לקוחות =====================
// כניסה: שם משתמש = מייל או טלפון (או שם משתמש שהוגדר), סיסמה = מספר הלקוח (אפשר לשנות בפורטל)

function hash_(salt, pass) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + '|' + String(pass), Utilities.Charset.UTF_8));
}
function portalSecret_() {
  const props = PropertiesService.getScriptProperties();
  let k = props.getProperty('PORTAL_SECRET');
  if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('PORTAL_SECRET', k); }
  return k;
}
function normUser_(u) {
  u = String(u || '').trim().toLowerCase();
  const digits = u.replace(/[^\d]/g, '');
  if (/^[\d\s+\-()]+$/.test(u) && digits.length >= 9) return digits.replace(/^972/, '0');
  return u;
}
function normPhone_(p) { const d = String(p || '').replace(/[^\d]/g, ''); return d ? d.replace(/^972/, '0') : ''; }

/** טוקן חתום ל-30 יום. משתנה אם הסיסמה משתנה */
function portalToken_(u) {
  const exp = Date.now() + 30 * 86400000;
  const payload = String(u['מזהה לקוח']) + '|' + String(u['שם משתמש'] || u['דוא"ל'] || u['טלפון']) + '|' + exp + '|' + String(u['סיסמה']).slice(0, 8);
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, portalSecret_()));
  return Utilities.base64EncodeWebSafe(payload) + '.' + sig;
}
function portalUserFromToken_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2) throw new Error('צריך להתחבר מחדש');
  const payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString();
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, portalSecret_()));
  if (sig !== parts[1]) throw new Error('צריך להתחבר מחדש');
  const f = payload.split('|');
  if (Number(f[2]) < Date.now()) throw new Error('צריך להתחבר מחדש');
  const users = readTable_(SH.PORTAL);
  const i = users.findIndex(u => String(u['מזהה לקוח']) === f[0] && String(u['שם משתמש'] || u['דוא"ל'] || u['טלפון']) === f[1] && String(u['סיסמה']).slice(0, 8) === f[3]);
  if (i < 0 || String(users[i]['פעיל']).trim() !== 'כן') throw new Error('צריך להתחבר מחדש');
  users[i]._row = i;
  return users[i];
}

function findPortalUser_(login) {
  const n = normUser_(login);
  if (!n) return -1;
  return readTable_(SH.PORTAL).findIndex(u => String(u['פעיל']).trim() === 'כן' && (
    (u['שם משתמש'] && String(u['שם משתמש']).trim().toLowerCase() === n) ||
    (u['דוא"ל'] && String(u['דוא"ל']).trim().toLowerCase() === n) ||
    (u['טלפון'] && normPhone_(u['טלפון']) === n)));
}

/** כל הבקשות מהפורטל */
function portal_(req) {
  try {
    const d = req.data || {};
    if (req.action === 'portalLogin') {
      const key = 'pl_' + normUser_(d.user).slice(0, 80);
      const cache = CacheService.getScriptCache();
      const tries = Number(cache.get(key) || 0);
      if (tries >= 6) return { ok: false, error: 'יותר מדי ניסיונות. נסו שוב בעוד 15 דקות' };
      // כניסה אחת לכולם: שם משתמש של צוות (סוכן / בעלים / משרד) → אפליקציית שטח
      const fr = fieldRoleFor_(d.user, d.pass);
      if (fr) { cache.remove(key); log_('כניסה', 'כניסה משותפת → אפליקציית שטח (' + fr + ')'); return { ok: true, data: { app: 'field', role: fr } }; }
      const i = findPortalUser_(d.user);
      const users = readTable_(SH.PORTAL);
      if (i < 0 || hash_(users[i]['מלח'], String(d.pass || '').trim()) !== users[i]['סיסמה']) {
        cache.put(key, String(tries + 1), 900);
        return { ok: false, error: 'שם המשתמש או הסיסמה לא נכונים' };
      }
      cache.remove(key);
      updateRow_(SH.PORTAL, i, { 'כניסה אחרונה': now_() });
      log_('פורטל', 'כניסה: ' + users[i]['שם לקוח']);
      return { ok: true, data: { app: 'portal', token: portalToken_(users[i]), name: users[i]['שם לקוח'] } };
    }
    const u = portalUserFromToken_(req.token);
    switch (req.action) {
      case 'portalData': return { ok: true, data: portalData_(u) };
      case 'portalOrder': return { ok: true, data: portalOrder_(u, d) };
      case 'portalPrefs': {
        updateRow_(SH.PORTAL, u._row, { 'מבצעים במייל': d.sales ? '' : 'לא' });
        log_('פורטל', (d.sales ? 'הצטרף' : 'הוסר') + ' ממייל המבצעים: ' + u['שם לקוח']);
        return { ok: true, data: { sales: !!d.sales } };
      }
      case 'portalPassword': {
        if (hash_(u['מלח'], String(d.old || '').trim()) !== u['סיסמה']) return { ok: false, error: 'הסיסמה הנוכחית לא נכונה' };
        const np = String(d.pass || '').trim();
        if (np.length < 6) return { ok: false, error: 'סיסמה חדשה — לפחות 6 תווים' };
        const salt = Utilities.getUuid();
        updateRow_(SH.PORTAL, u._row, { 'סיסמה': hash_(salt, np), 'מלח': salt });
        const fresh = readTable_(SH.PORTAL)[u._row];
        return { ok: true, data: { token: portalToken_(fresh) } };
      }
      default: return { ok: false, error: 'פעולה לא מוכרת' };
    }
  } catch (err) {
    if (!/להתחבר מחדש/.test(err.message)) { log_('שגיאה', 'פורטל ' + req.action + ': ' + err.message); serverError_('פורטל', req.action, err); }
    return { ok: false, error: err.message, relogin: /להתחבר מחדש/.test(err.message) };
  }
}

/** שלבי הזמנה ללקוח, לפי הגדרה בגיליון */
const PORTAL_STAGES = ['התקבלה', 'אושרה', 'בהכנה', 'נשלחה', 'סופקה'];
function stageOf_(prioStatus) {
  const st = String(prioStatus || '').trim();
  if (!st) return '';
  let found = '';
  String(setting_('פורטל - שלבי הזמנה') || '').split('|').forEach(part => {
    const i = part.indexOf(':'); if (i < 0) return;
    const stage = part.slice(0, i).trim();
    part.slice(i + 1).split(',').map(x => x.trim()).filter(Boolean).forEach(x => { if (!found && (st === x || st.indexOf(x) > -1)) found = stage; });
  });
  return found || 'אושרה';
}
function channelOf_(o) {
  if (o['מקור'] === 'פורטל') return 'הזמנה מהפורטל';
  if (o['סוכן'] && o['מקור'] !== 'פריוריטי') return 'דרך הסוכן ' + o['סוכן'];
  const map = {}; String(setting_('פורטל - ערוצים לפי סוכן') || '').split(';').forEach(x => { const kv = x.split('='); if (kv.length === 2) map[kv[0].trim()] = kv[1].trim(); });
  const code = String(o['קוד סוכן'] || '').trim();
  return map[code] || (code ? 'קוד סוכן ' + code : '');
}

/** מה הלקוח רואה: מוצרי האתר + מק"טים מפריוריטי עם מלאי, "הפריטים שלי", הזמנות עם שלבים, אשראי */
function portalData_(u) {
  const cid = String(u['מזהה לקוח']);
  const showPrices = String(setting_('פורטל - להציג מחירים')).trim() === 'כן';
  const showQty = String(setting_('פורטל - להציג כמות מלאי')).trim() === 'כן';
  const showSums = String(setting_('פורטל - להציג סכום בהזמנות')).trim() !== 'לא';
  const low = Number(setting_('פורטל - מלאי נמוך') || 5);
  const stockOf = p => {
    if (p['מלאי'] === '' || p['מלאי'] === undefined) return null;
    const q = Number(p['מלאי']); const o = { s: q <= 0 ? 'out' : (q <= low ? 'low' : 'in') };
    if (showQty) o.q = q; return o;
  };
  const products = readTable_(SH.PRODUCTS).filter(p => p['מקט'] && String(p['פעיל']).trim() !== 'לא').map(p => {
    const o = { sku: p['מקט'], model: p['דגם'] || p['תיאור'], desc: p['תיאור'], size: p['מידה'], cat: p['קטגוריה'], img: p['תמונה'], link: p['קישור באתר'], about: p['תיאור באתר'], sale: String(p['מבצע']).trim() === 'כן' };
    const st = stockOf(p); if (st) o.stock = st;
    if (showPrices) o.price = Number(p['מחיר'] || 0) || '';
    return o;
  });
  // מוצרי האתר, עם המק"טים של פריוריטי שמתחילים במק"ט של האתר
  const skusUp = products.map(p => String(p.sku).toUpperCase());
  const site = readTable_(SH.SITE).map(w => {
    const ws = String(w['מקט'] || '').trim().toUpperCase();
    const parts = ws.length >= 3 ? products.filter((p, i) => skusUp[i].indexOf(ws) === 0).map(p => p.sku) : [];
    return { id: w['מזהה'], name: w['שם'], sku: w['מקט'], link: w['קישור'], img: w['תמונה'], cats: String(w['קטגוריות'] || '').split(' | ').filter(Boolean), sale: w['מבצע'] === 'כן',
      inStock: w['במלאי באתר'] !== 'לא', colors: w['צבעים'], sizes: w['מידות'], about: w['תיאור'], parts: parts };
  });
  // מה הלקוח קנה בעבר (פריוריטי + אפליקציה + פורטל)
  const mine = {};
  const addL = (sku, qty, date) => {
    if (!sku) return; const m = mine[sku] || (mine[sku] = { sku: String(sku), lastQty: 0, lastDate: '', times: 0, total: 0 });
    m.times++; m.total += Number(qty || 0);
    if (String(date) >= m.lastDate) { m.lastDate = String(date).slice(0, 10); m.lastQty = Number(qty || 0); }
  };
  const pLinesAll = readTable_(SH.P_LINES).filter(l => String(l['מזהה לקוח']) === cid);
  pLinesAll.forEach(l => addL(l['מקט'], l['כמות'], l['תאריך']));
  const lines = readTable_(SH.LINES);
  lines.filter(l => String(l['מזהה לקוח']) === cid).forEach(l => addL(l['מקט'], l['כמות'], l['תאריך']));
  // הזמנות: מהאפליקציה/פורטל + מפריוריטי, עם שלב, סכום וערוץ
  const pOrders = readTable_(SH.P_ORDERS).filter(o => String(o['מזהה לקוח']) === cid);
  const pByNum = {}; pOrders.forEach(o => pByNum[String(o['מספר הזמנה'])] = o);
  const myOrders = readTable_(SH.ORDERS).filter(o => String(o['מזהה לקוח']) === cid);
  const used = {};
  const orders = myOrders.map(o => {
    const num = String(o['מספר בפריוריטי'] || ''); const po = num ? pByNum[num] : null; if (num) used[num] = 1;
    let stage = po ? stageOf_(po['סטטוס']) : (num ? 'אושרה' : 'התקבלה');
    if (o['סטטוס פריוריטי'] === 'בדיקה - לא נשלח') stage = 'התקבלה';
    const r = { id: o['מזהה'], date: o['תאריך'], units: Number(o['יחידות'] || 0), number: num, ref: o['אסמכתא לקוח'], channel: channelOf_(o), stage: stage, supplied: stage === 'סופקה',
      canceled: !!(po && /מבוטל|בוטל/.test(String(po['סטטוס']))),
      test: o['סטטוס פריוריטי'] === 'בדיקה - לא נשלח', payment: o['תשלום'] || '', hold: o['סטטוס פריוריטי'] === 'ממתין לאישור אשראי', rejected: String(o['סטטוס פריוריטי']).indexOf('לא אושרה') === 0,
      lines: lines.filter(l => l['מזהה הזמנה'] === o['מזהה']).map(l => ({ sku: l['מקט'], model: l['דגם'] || l['תיאור'], size: l['מידה'], qty: Number(l['כמות']) })) };
    if (showSums) r.total = po ? Number(po['סכום'] || 0) : Number(o['סכום משוער'] || 0);
    return r;
  });
  pOrders.filter(o => !used[String(o['מספר הזמנה'])]).forEach(o => {
    const ls = pLinesAll.filter(l => String(l['מספר הזמנה']) === String(o['מספר הזמנה']));
    const stage = stageOf_(o['סטטוס']) || 'אושרה';
    const r = { id: o['מספר הזמנה'], date: o['תאריך'], units: ls.reduce((a, l) => a + Number(l['כמות'] || 0), 0), number: o['מספר הזמנה'], channel: channelOf_({ 'מקור': 'פריוריטי', 'קוד סוכן': o['קוד סוכן'] }),
      canceled: /מבוטל|בוטל/.test(String(o['סטטוס'])), stage: stage, supplied: stage === 'סופקה', lines: ls.map(l => { const pp = partFromPriority_({ PARTNAME: l['מקט'], PARTDES: l['תיאור'] }); return { sku: l['מקט'], model: pp['דגם'], size: pp['מידה'], qty: Number(l['כמות']) }; }) };
    if (showSums) r.total = Number(o['סכום'] || 0);
    orders.push(r);
  });
  orders.sort((a, b) => String(b.date).localeCompare(String(a.date)));
  return {
    name: u['שם לקוח'], custId: cid, test: String(u['בדיקה']).trim() === 'כן', showPrices: showPrices,
    phone: setting_('פורטל - טלפון משרד') || '', site: setting_('אתר - כתובת') || '',
    products: products, siteProducts: site, mine: Object.keys(mine).map(k => mine[k]), orders: orders.slice(0, 60), stages: PORTAL_STAGES,
    credit: creditFor_(u, cid), payMode: payModeFor_(u, cid), salesMail: String(u['מבצעים במייל'] || '').trim() !== 'לא'
  };
}

/** אשראי ואובליגו ללקוח: מוצג אם יש לו מסגרת בפריוריטי, או שסימנתם "הצג אובליגו" */
function creditFor_(u, cid) {
  const c = readTable_(SH.CUSTOMERS).find(x => String(x['מזהה']) === cid) || {};
  const limit = Number(c['מסגרת אשראי'] || 0), obl = Number(c['אובליגו'] || 0), debt = Number(c['חוב פתוח'] || 0);
  const flagged = String(u['הצג אובליגו']).trim() === 'כן';
  if (!(limit > 0) && !flagged) return null;
  const used = obl > 0 ? obl : debt; // אובליגו (חוב + הזמנות פתוחות + צ'קים) אם יש; אחרת החוב הפתוח
  return { limit: Math.round(limit), used: Math.round(used), free: limit > 0 ? Math.round(limit - used) : null, obligo: obl ? Math.round(obl) : null,
    terms: c['תנאי תשלום פריוריטי'] || termsFor_(c), updated: c['אשראי עודכן'] || c['חוב עודכן'] || '' };
}

/** האם הלקוח משלם בפורטל: עמודה ידנית ("כן"/"לא") קובעת. אחרת — לפי פריוריטי: יש אשראי/תנאי שוטף = לא משלם בפורטל */
function payModeFor_(u, cid) {
  const manual = String(u['תשלום בפורטל'] || '').trim();
  if (manual === 'כן') return 'prepay';
  if (manual === 'לא') return 'credit';
  const c = readTable_(SH.CUSTOMERS).find(x => String(x['מזהה']) === cid) || {};
  const terms = String(c['תנאי תשלום פריוריטי'] || '');
  if (Number(c['מסגרת אשראי'] || 0) > 0 || /שוטף|\d{2}/.test(terms)) return 'credit';
  if (/מזומן|מראש|אשראי מיידי/.test(terms)) return 'prepay';
  return 'credit'; // ברירת מחדל: לקוחות עסקיים קיימים — בלי תשלום בפורטל
}

function portalStatus_(o) {
  const st = o['סטטוס פריוריטי'];
  if (o['מספר בפריוריטי']) return 'התקבלה';
  if (st === 'בדיקה - לא נשלח') return 'הזמנת בדיקה';
  if (st === 'נכשל') return 'בטיפול המשרד';
  if (st === 'ממתין לאישור אשראי') return 'ממתינה לאישור אשראי מהמשרד';
  return 'נשלחה, ממתינה לאישור';
}

/** הזמנה מהפורטל → גיליון → פריוריטי (דרך הגשר) + מיילים */
function portalOrder_(u, d) {
  const prods = {}; readTable_(SH.PRODUCTS).forEach(p => { if (p['מקט'] && String(p['פעיל']).trim() !== 'לא') prods[String(p['מקט'])] = p; });
  const raw = (d.lines || []).filter(l => Number(l.qty) > 0);
  if (!raw.length) throw new Error('הסל ריק');
  if (raw.length > 400) throw new Error('יותר מדי שורות בהזמנה אחת');
  // פריט מהאתר שעוד אין לו מק"ט מלא בפריוריטי: "מקט/צבע/מידה" — נבדק מול צבעים ומידות שבאתר
  let siteMap = null; let hasSite = false;
  const list = v => String(v || '').split(',').map(x => x.trim()).filter(Boolean);
  const sitePart = (sku) => {
    const m = String(sku).match(/^([^/]+)\/([^/]*)\/([^/]*)$/); if (!m) return null;
    if (!siteMap) { siteMap = {}; readTable_(SH.SITE).forEach(w => { siteMap[String(w['מקט'] || ('W' + w['מזהה']))] = w; }); }
    const w = siteMap[m[1]]; if (!w) return null;
    const cols = list(w['צבעים']), sizes = list(w['מידות']);
    if (!(cols.length ? cols.indexOf(m[2]) >= 0 : m[2] === 'כללי') || !(sizes.length ? sizes.indexOf(m[3]) >= 0 : m[3] === 'OS')) return null;
    return { 'מקט': String(sku), 'דגם': w['שם'] + (cols.length > 1 ? ' ' + m[2] : ''), 'תיאור': w['שם'] + ' ' + m[2] + ' ' + m[3], 'מידה': m[3], 'מחיר': 0, _site: true };
  };
  const lines = raw.map(l => {
    let p = prods[String(l.sku)];
    if (!p) { p = sitePart(l.sku); if (p) hasSite = true; }
    if (!p) throw new Error('פריט לא קיים: ' + l.sku);
    const q = Math.round(Number(l.qty)); if (!(q > 0 && q <= 9999)) throw new Error('כמות לא תקינה: ' + l.sku);
    return { p: p, qty: q };
  });
  const test = String(u['בדיקה']).trim() === 'כן';
  const cid = String(u['מזהה לקוח']);
  const cust = readTable_(SH.CUSTOMERS).find(c => String(c['מזהה']) === cid) || {};
  const units = lines.reduce((a, l) => a + l.qty, 0);
  const est = lines.reduce((a, l) => a + l.qty * Number(l.p['מחיר'] || 0), 0);
  const order = {
    'מזהה': uid_('W'), 'תאריך': today_(), 'שעה': time_(), 'סוכן': 'פורטל', 'מזהה לקוח': cid, 'שם לקוח': u['שם לקוח'], 'אזור': cust['אזור'] || '',
    'מזהה ביקור': '', 'שורות': lines.length, 'יחידות': units, 'סכום משוער': Math.round(est), 'הערות': String(d.notes || '').slice(0, 300),
    'סטטוס פריוריטי': test ? 'בדיקה - לא נשלח' : (hasSite ? 'לטיפול המשרד' : 'ממתין'), 'מספר בפריוריטי': '', 'שגיאה': '', 'מקור': 'פורטל', 'אסמכתא לקוח': String(d.ref || '').slice(0, 40),
    'תשלום': payModeFor_(u, cid) === 'prepay' ? 'ממתין לתשלום' : 'שוטף'
  };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    appendRows_(SH.ORDERS, [order]);
    appendRows_(SH.LINES, lines.map(l => ({ 'מזהה הזמנה': order['מזהה'], 'תאריך': order['תאריך'], 'מזהה לקוח': cid, 'מקט': l.p['מקט'], 'דגם': l.p['דגם'] || '', 'תיאור': l.p['תיאור'] || '', 'מידה': l.p['מידה'] || '',
      'כמות': l.qty, 'מחיר': Number(l.p['מחיר'] || 0), 'סה"כ': Math.round(l.qty * Number(l.p['מחיר'] || 0)), 'מחיר מחירון': Number(l.p['מחיר'] || 0) || '', 'מחיר מוצע': '' })));
  } finally { lock.releaseLock(); }
  // הזמנה גדולה מהאשראי הפנוי — לא נכנסת לפריוריטי עד שהמשרד מאשר
  const credit = creditFor_(u, cid);
  const overCredit = !test && credit && credit.free !== null && est > 0 && est > credit.free;
  if (overCredit) {
    markOrder_(order['מזהה'], { 'סטטוס פריוריטי': 'ממתין לאישור אשראי', 'אישור אשראי': 'ממתין' });
    order['סטטוס פריוריטי'] = 'ממתין לאישור אשראי';
    try { emailCreditApproval_(order, credit, est); } catch (e) { log_('מייל', 'בקשת אישור אשראי נכשלה: ' + e.message); }
  } else if (!test && hasSite) {
    log_('פורטל', 'הזמנה ' + order['מזהה'] + ' כוללת פריטים מהאתר בלי מק"ט מלא בפריוריטי — להקלדה במשרד');
  } else if (!test) {
    const res = sendOrderToPriority_(order['מזהה']);
    order['סטטוס פריוריטי'] = res.status; order['מספר בפריוריטי'] = res.number || '';
  }
  log_('פורטל', 'הזמנה ' + order['מזהה'] + ' — ' + u['שם לקוח'] + ' — ' + units + ' יח\'' + (test ? ' (בדיקה)' : ''));
  try { emailOrder_(order, null, 'פורטל'); } catch (e) { log_('מייל', 'מייל הזמנת פורטל נכשל: ' + e.message); }
  try {
    if (u['דוא"ל']) {
      const ls = readTable_(SH.LINES).filter(l => l['מזהה הזמנה'] === order['מזהה']);
      MailApp.sendEmail({ to: String(u['דוא"ל']), subject: 'קיבלנו את ההזמנה שלך — CARGO', name: 'CARGO',
        htmlBody: wrapEmail_('תודה, קיבלנו את ההזמנה', '<p>שלום ' + esc_(u['שם לקוח']) + ',</p><p>ההזמנה שלך התקבלה (' + units + ' יחידות)' + (order['אסמכתא לקוח'] ? ', אסמכתא: ' + esc_(order['אסמכתא לקוח']) : '') + '.</p>' +
          '<table cellpadding="4" style="border-collapse:collapse;font-size:13px">' + ls.map(l => '<tr><td>' + esc_(l['דגם'] || l['תיאור']) + '</td><td>' + esc_(l['מידה']) + '</td><td><b>' + esc_(l['כמות']) + '</b></td></tr>').join('') + '</table>' +
          '<p>נעדכן כשההזמנה תצא. אפשר לראות אותה גם בפורטל, ב"ההזמנות שלי".</p><p>תודה, צוות CARGO</p>') });
    }
  } catch (e) { log_('מייל', 'אישור ללקוח נכשל: ' + e.message); }
  return { id: order['מזהה'], status: portalStatus_(order), units: units, payment: order['תשלום'], creditHold: !!overCredit };
}

// ----- מיילים ללקוח: נקלטה, נשלחה, עדכון אחרי שבוע -----
function portalEmailOf_(cid) {
  const u = readTable_(SH.PORTAL).find(x => String(x['מזהה לקוח']) === String(cid) && String(x['פעיל']).trim() === 'כן' && x['דוא"ל']);
  return u ? String(u['דוא"ל']) : '';
}
function stepperEmail_(stage) {
  const cur = Math.max(0, PORTAL_STAGES.indexOf(stage));
  return '<table cellpadding="0" cellspacing="0" style="width:100%;margin:12px 0;font-size:12px;text-align:center"><tr>' + PORTAL_STAGES.map((x, i) => {
    const done = i < cur || (i === cur && i === PORTAL_STAGES.length - 1), now = i === cur && !done;
    return '<td style="padding:4px"><div style="width:26px;height:26px;line-height:26px;border-radius:13px;margin:0 auto 4px;color:#fff;font-weight:bold;background:' + (done ? '#1f9d55' : now ? '#952f33' : '#d9d6d2') + '">' + (done ? '✓' : (i + 1)) + '</div><span style="color:' + (now ? '#952f33' : done ? '#333' : '#999') + ';font-weight:bold">' + x + '</span></td>';
  }).join('') + '</tr></table>';
}
function orderLinesHtml_(orderId) {
  return '<table cellpadding="4" style="border-collapse:collapse;font-size:13px">' + readTable_(SH.LINES).filter(l => l['מזהה הזמנה'] === orderId)
    .map(l => '<tr><td>' + esc_(l['דגם'] || l['תיאור']) + '</td><td>' + esc_(l['מידה']) + '</td><td><b>' + esc_(l['כמות']) + '</b></td></tr>').join('') + '</table>';
}
function customerMail_(o, subject, title, body) {
  const to = portalEmailOf_(o['מזהה לקוח']); if (!to) return false;
  MailApp.sendEmail({ to: to, subject: subject, name: 'CARGO', htmlBody: wrapEmail_(title, '<p>שלום ' + esc_(o['שם לקוח']) + ',</p>' + body +
    '<p style="margin-top:16px"><a href="' + setting_('פורטל - קישור') + '" style="background:#952f33;color:#fff;padding:10px 18px;border-radius:10px;text-decoration:none;font-weight:bold">להזמנות שלי בפורטל</a></p><p>תודה, צוות CARGO</p>') });
  return true;
}
/** ההזמנה נקלטה בפריוריטי → מייל ללקוח (רק הזמנות מהפורטל) */
function onOrderAccepted_(orderId, num) {
  try {
    const orders = readTable_(SH.ORDERS); const i = orders.findIndex(o => o['מזהה'] === orderId); if (i < 0) return;
    const o = orders[i]; if (o['מקור'] !== 'פורטל' || o['מייל נקלט']) return;
    if (customerMail_(o, 'ההזמנה שלך נקלטה — מספר ' + num, 'ההזמנה נקלטה במערכת ✓',
      '<p>ההזמנה שלכם מ-' + esc_(o['תאריך']) + ' נקלטה במערכת שלנו בהצלחה.</p><p>מספר הזמנה: <b>' + esc_(num) + '</b></p>' + stepperEmail_('אושרה') + orderLinesHtml_(orderId)))
      updateRow_(SH.ORDERS, i, { 'מייל נקלט': now_() });
  } catch (e) { log_('מייל', 'מייל "נקלטה" נכשל: ' + e.message); }
}
/** כשהזמנת פורטל עוברת בפריוריטי ל"נשלחה" → מייל ללקוח, פעם אחת */
function notifyStageChanges_(prioOrders) {
  const F = PRIORITY_FIELDS; const st = {};
  prioOrders.forEach(o => st[String(o[F.orderNumber])] = o[F.orderStatus] || '');
  const orders = readTable_(SH.ORDERS);
  orders.forEach((o, i) => {
    const num = String(o['מספר בפריוריטי'] || '');
    if (o['מקור'] !== 'פורטל' || !num || st[num] === undefined || o['מייל נשלחה']) return;
    if (stageOf_(st[num]) !== 'נשלחה') return; // רק כשיצאה. על "סופקה" לא שולחים
    if (customerMail_(o, 'ההזמנה שלך בדרך אליך 🚚', 'ההזמנה יצאה אליכם',
      '<p>הזמנה מספר <b>' + esc_(num) + '</b> יצאה מהמחסן ובדרך אליכם.</p>' + stepperEmail_('נשלחה')))
      updateRow_(SH.ORDERS, i, { 'מייל נשלחה': now_() });
  });
}
// ----- מבצעים שבועיים מהאתר ללקוחות הפורטל -----
const HE_DAYS_ = ['ראשון', 'שני', 'שלישי', 'רביעי', 'חמישי', 'שישי', 'שבת'];
/** רץ כל בוקר ב-09:00; שולח רק ביום שנבחר. לא פעיל = תצוגה לבעלים בלבד (פעם בשבוע) */
function weeklySalesEmail(force) {
  const want = String(setting_('מבצעים שבועיים - יום') || 'ראשון').trim();
  const dayNum = Math.floor(Date.parse(today_() + 'T12:00:00Z') / 86400000); // ימים מ-1.1.1970 (יום חמישי)
  const today = HE_DAYS_[(dayNum + 4) % 7];
  if (force !== true && today !== want) return 0;
  const weekKey = 'w' + Math.floor((dayNum + 4) / 7); // שבוע שמתחיל ביום ראשון
  const props = PropertiesService.getScriptProperties();
  if (force !== true && props.getProperty('SALES_WEEK') === weekKey) return 0;
  const sale = readTable_(SH.SITE).filter(w => w['מבצע'] === 'כן' && w['במלאי באתר'] !== 'לא');
  if (!sale.length) { log_('מבצעים', 'אין פריטים במבצע באתר — לא נשלח מייל'); return 0; }
  const link = String(setting_('פורטל - קישור') || '');
  const exec = (() => { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } })();
  const go = (cid) => cid && exec ? exec + '?sc=' + encodeURIComponent(cid) + '&k=' + salesSig_(cid, 'c') + '&w=' + weekKey : link;
  const cards = (cid) => sale.slice(0, 12).map(w => '<td width="50%" style="padding:6px;vertical-align:top"><a href="' + esc_(go(cid)) + '" style="text-decoration:none;color:#1d1d1f">' +
    (w['תמונה'] ? '<img src="' + esc_(w['תמונה']) + '" alt="" width="260" style="width:100%;max-width:260px;height:auto;border-radius:10px;background:#f3f3f3;display:block">' : '') +
    '<div style="font-weight:bold;font-size:14px;margin-top:6px">' + esc_(w['שם']) + '</div><div style="color:#952f33;font-size:12px;font-weight:bold">מבצע · מק"ט ' + esc_(w['מקט']) + '</div></a></td>');
  const rowsOf = (cid) => { const c = cards(cid); let r = ''; for (let k = 0; k < c.length; k += 2) r += '<tr>' + c[k] + (c[k + 1] || '<td></td>') + '</tr>'; return r; };
  const body = (name, cid) => wrapEmail_('המבצעים של השבוע ב-CARGO', '<p>שלום' + (name ? ' ' + esc_(name) : '') + ',</p><p>אלה הפריטים שבמבצע השבוע' + (sale.length > 12 ? ' (מוצגים 12 מתוך ' + sale.length + ')' : '') + '. מזמינים בפורטל בכמה לחיצות — לפי צבע ומידה.</p>' +
    '<table width="100%" cellpadding="0" cellspacing="0" style="max-width:560px">' + rowsOf(cid) + '</table>' +
    '<p style="margin-top:18px"><a href="' + esc_(go(cid)) + '" style="background:#952f33;color:#fff;padding:12px 22px;border-radius:10px;text-decoration:none;font-weight:bold">להזמנה בפורטל</a></p>' +
    '<p style="color:#888;font-size:12px">לא רוצים לקבל את המייל הזה? ' + (cid && exec ? '<a href="' + esc_(exec + '?unsub=' + encodeURIComponent(cid) + '&k=' + salesSig_(cid, 'u')) + '" style="color:#888">להסרה בלחיצה</a>' : 'השיבו "הסר"') + ' — או בפורטל, תחת "החשבון שלי".</p>');
  const live = String(setting_('מבצעים שבועיים - פעיל')).trim() === 'כן';
  let sent = 0;
  if (!live) {
    const to = ownerEmails_(); if (to) { MailApp.sendEmail({ to: to, subject: '[תצוגה] מייל המבצעים השבועי — ' + sale.length + ' פריטים', name: 'CARGO', htmlBody: '<p style="background:#fff4c2;padding:8px;font-family:Arial">זו תצוגה בלבד. כדי לשלוח ללקוחות: בגיליון הגדרות, "מבצעים שבועיים - פעיל" = כן.</p>' + body('', '') }); sent = 1; }
  } else {
    const seen = {};
    readTable_(SH.PORTAL).filter(u => String(u['פעיל']).trim() === 'כן' && String(u['בדיקה']).trim() !== 'כן' && u['דוא"ל'] && String(u['מבצעים במייל'] || '').trim() !== 'לא' && !/הסר/.test(String(u['הערות'] || ''))).forEach(u => {
      const to = String(u['דוא"ל']).trim().toLowerCase(); if (seen[to]) return; seen[to] = 1;
      if (MailApp.getRemainingDailyQuota() < 5) return;
      try { MailApp.sendEmail({ to: String(u['דוא"ל']), subject: 'המבצעים של השבוע ב-CARGO 🔥', name: 'CARGO', htmlBody: body(u['שם לקוח'], String(u['מזהה לקוח'])) }); sent++; } catch (e) { log_('מבצעים', 'נכשל ל-' + u['שם לקוח'] + ': ' + e.message); }
    });
  }
  if (force !== true) props.setProperty('SALES_WEEK', weekKey);
  log_('מבצעים', (live ? 'נשלח ל-' + sent + ' לקוחות' : 'נשלחה תצוגה לבעלים') + ' · ' + sale.length + ' פריטים במבצע');
  return sent;
}

function salesSig_(cid, kind) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature('sales|' + kind + '|' + cid, portalSecret_())).slice(0, 20);
}
function portalUserByCid_(cid) { const all = readTable_(SH.PORTAL); const i = all.findIndex(x => String(x['מזהה לקוח']) === String(cid)); return i < 0 ? null : Object.assign({ _row: i }, all[i]); }
/** לחיצה על קישור במייל המבצעים → נרשם (רשימה חמה לסוכן) ומעביר לפורטל */
function salesClick_(cid, sig, week) {
  const link = String(setting_('פורטל - קישור') || '');
  if (sig === salesSig_(cid, 'c')) {
    try { const u = portalUserByCid_(cid); appendRows_(SH.CLICKS, [{ 'זמן': now_(), 'תאריך': today_(), 'שבוע': String(week || ''), 'מזהה לקוח': String(cid), 'שם לקוח': u ? u['שם לקוח'] : '', 'פעולה': 'לחץ על מייל מבצעים' }]); } catch (e) { log_('מבצעים', 'רישום קליק נכשל: ' + e.message); }
  }
  return '<meta name="viewport" content="width=device-width,initial-scale=1"><div style="font-family:Arial;text-align:center;padding:40px" dir="rtl">מעבירים אתכם לפורטל ההזמנות…<br><br><a href="' + esc_(link) + '" target="_top">להמשך לחצו כאן</a></div><script>window.top.location.href=' + JSON.stringify(link) + ';</script>';
}
function salesUnsub_(cid, sig) {
  if (sig !== salesSig_(cid, 'u')) return '<p dir="rtl" style="font-family:Arial;padding:30px">הקישור לא תקין.</p>';
  const u = portalUserByCid_(cid);
  if (u) { readTable_(SH.PORTAL).forEach((x, i) => { if (String(x['מזהה לקוח']) === String(cid)) updateRow_(SH.PORTAL, i, { 'מבצעים במייל': 'לא' }); }); log_('מבצעים', 'הוסר מהמייל: ' + u['שם לקוח']); }
  return '<meta name="viewport" content="width=device-width,initial-scale=1"><div dir="rtl" style="font-family:Arial;text-align:center;padding:40px"><h2>הוסרתם ממייל המבצעים ✓</h2><p>אפשר להצטרף שוב בכל רגע בפורטל, תחת "החשבון שלי".</p></div>';
}
/** רשימה חמה: לקוחות שלחצו על מייל המבצעים ב-X הימים האחרונים */
function salesHotList_(days) {
  const from = Utilities.formatDate(new Date(Date.now() - (days || 7) * 86400000), TZ, 'yyyy-MM-dd');
  const by = {};
  readTable_(SH.CLICKS).filter(c => String(c['תאריך']) >= from).forEach(c => {
    const k = String(c['מזהה לקוח']); const x = by[k] || (by[k] = { id: k, name: c['שם לקוח'], clicks: 0, last: '' });
    x.clicks++; if (String(c['זמן']) > x.last) x.last = String(c['זמן']);
  });
  return Object.keys(by).map(k => by[k]).sort((a, b) => b.clicks - a.clicks || (b.last > a.last ? 1 : -1)).slice(0, 30);
}

// ----- אישור אשראי: הזמנה מעל האשראי הפנוי -----
function creditSig_(orderId, ok) {
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(String(orderId) + '|' + (ok ? 'Y' : 'N'), portalSecret_())).slice(0, 24);
}
function emailCreditApproval_(o, credit, est) {
  const to = ownerEmails_(); if (!to) return;
  const base = ScriptApp.getService().getUrl();
  const yes = base + '?approve=' + encodeURIComponent(o['מזהה']) + '&sig=' + creditSig_(o['מזהה'], true);
  const no = base + '?reject=' + encodeURIComponent(o['מזהה']) + '&sig=' + creditSig_(o['מזהה'], false);
  MailApp.sendEmail({ to: to, subject: '⚠ אישור אשראי — ' + o['שם לקוח'] + ' — ₪' + Math.round(est).toLocaleString(), name: 'CARGO שטח',
    htmlBody: wrapEmail_('הזמנה מהפורטל מעל האשראי הפנוי', '<p><b>' + esc_(o['שם לקוח']) + '</b> (' + esc_(o['מזהה לקוח']) + ') הזמין בפורטל בסך משוער <b>₪' + Math.round(est).toLocaleString() + '</b>.</p>' +
      '<p>אובליגו ₪' + (credit.limit || 0).toLocaleString() + ' · יתרת חוב ₪' + (credit.used || 0).toLocaleString() + ' · <b style="color:#c00">פנוי להזמנות ₪' + (credit.free || 0).toLocaleString() + '</b></p>' +
      creditContext_(o['מזהה לקוח']) + orderLinesHtml_(o['מזהה']) +
      '<p>ההזמנה <b>לא</b> נכנסה לפריוריטי עד שתחליטו:</p><p><a href="' + yes + '" style="background:#1f9d55;color:#fff;padding:10px 18px;border-radius:10px;text-decoration:none;font-weight:bold">✓ לאשר ולשלוח לפריוריטי</a> &nbsp; <a href="' + no + '" style="background:#d64545;color:#fff;padding:10px 18px;border-radius:10px;text-decoration:none;font-weight:bold">✗ לא לאשר</a></p>') });
}
/** תמונת מצב של הלקוח להחלטה מהירה: קניות ב-12 חודשים, ממוצע חודשי, חוב פתוח, הזמנה אחרונה */
function creditContext_(cid) {
  const c = readTable_(SH.CUSTOMERS).find(x => String(x['מזהה']) === String(cid)) || { 'מזהה': cid };
  const ins = custInsights_([c])[String(cid)] || {};
  const year = Math.round((ins.avgMonthly || 0) * 12);
  const debt = Number(c['חוב פתוח'] || 0);
  const row = (k, v, color) => '<tr><td style="color:#666;padding:3px 10px 3px 0">' + k + '</td><td style="font-weight:bold;' + (color ? 'color:' + color : '') + '">' + v + '</td></tr>';
  return '<table style="border-collapse:collapse;font-size:14px;margin:6px 0 12px;background:#f7f6f4;border-radius:8px;padding:6px">' +
    row('קנה ב-12 החודשים האחרונים', '₪' + year.toLocaleString() + (ins.orders ? ' (' + ins.orders + ' הזמנות)' : '')) +
    row('ממוצע חודשי', '₪' + Math.round(ins.avgMonthly || 0).toLocaleString()) +
    row('חוב פתוח', debt ? '₪' + Math.round(debt).toLocaleString() : 'אין', debt ? '#c00' : '#1f9d55') +
    row('הזמנה אחרונה', ins.lastOrder ? esc_(ins.lastOrder) + ' (לפני ' + ins.daysSince + ' ימים)' : '—') +
    (ins.alert ? row('מגמה', '⚠ ' + esc_(ins.alert), '#c00') : '') +
    row('תנאי תשלום', esc_(c['תנאי תשלום פריוריטי'] || termsFor_(c))) + '</table>';
}

/** לחיצה על "לאשר" / "לא לאשר" מהמייל */
function creditDecision_(orderId, ok, sig) {
  const page = (t, m) => '<div dir="rtl" style="font-family:Arial;max-width:520px;margin:60px auto;text-align:center"><h2 style="color:#952f33">' + t + '</h2><p>' + m + '</p></div>';
  if (!orderId || sig !== creditSig_(orderId, ok)) return page('קישור לא תקין', 'פתחו את הקישור מהמייל המקורי.');
  const orders = readTable_(SH.ORDERS); const i = orders.findIndex(o => o['מזהה'] === orderId);
  if (i < 0) return page('ההזמנה לא נמצאה', '');
  const o = orders[i];
  if (o['אישור אשראי'] && o['אישור אשראי'] !== 'ממתין') return page('כבר טופל', 'ההזמנה כבר ' + esc_(o['אישור אשראי']) + '.');
  if (!ok) {
    updateRow_(SH.ORDERS, i, { 'אישור אשראי': 'לא אושרה ' + now_(), 'סטטוס פריוריטי': 'לא אושרה (אשראי)' });
    log_('פורטל', 'אשראי לא אושר: ' + orderId);
    return page('ההזמנה לא אושרה', 'ההזמנה של ' + esc_(o['שם לקוח']) + ' לא תישלח לפריוריטי. כדאי ליצור קשר עם הלקוח.');
  }
  updateRow_(SH.ORDERS, i, { 'אישור אשראי': 'אושרה ' + now_(), 'סטטוס פריוריטי': 'ממתין' });
  const res = sendOrderToPriority_(orderId);
  log_('פורטל', 'אשראי אושר: ' + orderId + ' → ' + res.status);
  return page('✓ ההזמנה אושרה', 'ההזמנה של ' + esc_(o['שם לקוח']) + ' ' + (res.status === 'נשלח' ? 'נכנסה לפריוריטי (' + esc_(res.number) + ').' : res.status === 'ממתין' ? 'תיכנס לפריוריטי דרך הגשר תוך 15 דקות.' : 'סטטוס: ' + esc_(res.status)));
}

/** מריצים מהעורך: פותח משתמשי פורטל ללקוחות הקיימים שיש להם מייל או טלפון (לא שולח מיילים) */
function createPortalAccounts() {
  const users = readTable_(SH.PORTAL);
  const have = {}; users.forEach(u => have[String(u['מזהה לקוח'])] = 1);
  const add = [];
  readTable_(SH.CUSTOMERS).forEach(c => {
    const id = String(c['מזהה'] || '').trim();
    if (!id || have[id] || String(c['סטטוס']).indexOf('חדש') === 0) return;
    const email = String(c['דוא"ל'] || '').trim().toLowerCase(), phone = normPhone_(c['טלפון']);
    if (!email && !phone) return;
    const salt = Utilities.getUuid();
    add.push({ 'מזהה לקוח': id, 'שם לקוח': c['שם'], 'שם משתמש': '', 'דוא"ל': email, 'טלפון': phone, 'סיסמה': hash_(salt, id), 'מלח': salt, 'פעיל': 'כן', 'בדיקה': '', 'נשלח מייל': '', 'כניסה אחרונה': '', 'הערות': '' });
  });
  appendRows_(SH.PORTAL, add);
  Logger.log('נפתחו ' + add.length + ' משתמשים בפורטל (לא נשלחו מיילים)');
  return add.length;
}

/** מריצים מהעורך: שולח ללקוחות מייל עם פרטי הכניסה — רק למי שבעמודה "נשלח מייל" כתוב "לשלוח" */
function sendPortalInvites() {
  const users = readTable_(SH.PORTAL); const link = setting_('פורטל - קישור'); let n = 0;
  users.forEach((u, i) => {
    if (String(u['נשלח מייל']).trim() !== 'לשלוח' || !u['דוא"ל'] || String(u['פעיל']).trim() !== 'כן') return;
    MailApp.sendEmail({ to: String(u['דוא"ל']), subject: 'מעכשיו מזמינים מ-CARGO בקליק', name: 'CARGO',
      htmlBody: wrapEmail_('הפורטל של CARGO פתוח בשבילכם', '<p>שלום ' + esc_(u['שם לקוח']) + ',</p><p>פתחנו לכם גישה לפורטל ההזמנות של CARGO: רואים את הפריטים שאתם מזמינים תמיד, מזמינים שוב בלחיצה, ורואים מבצעים ופריטים חדשים.</p>' +
        '<p><b>כניסה:</b> <a href="' + link + '">' + link + '</a><br>שם משתמש: <b>' + esc_(u['דוא"ל']) + '</b><br>סיסמה: <b>מספר הלקוח שלכם אצלנו</b> (מופיע בחשבונית)</p><p>אפשר לשנות סיסמה בתוך הפורטל.</p><p>צוות CARGO</p>') });
    updateRow_(SH.PORTAL, i, { 'נשלח מייל': now_() }); n++;
  });
  Logger.log('נשלחו ' + n + ' הזמנות לפורטל');
  return n;
}

/** משתמש בדיקה לשי (הזמנות שלו לא נשלחות לפריוריטי) */
function ensurePortalDemoUser_() {
  const users = readTable_(SH.PORTAL);
  if (users.some(u => String(u['שם משתמש']).toLowerCase() === 'shayz')) return;
  const salt = Utilities.getUuid();
  appendRows_(SH.PORTAL, [{ 'מזהה לקוח': '99999', 'שם לקוח': 'שי זקרי (בדיקה)', 'שם משתמש': 'shayz', 'דוא"ל': 'shayz@newjeans.co.il', 'טלפון': '', 'סיסמה': hash_(salt, '99999'), 'מלח': salt,
    'פעיל': 'כן', 'בדיקה': 'כן', 'נשלח מייל': '', 'כניסה אחרונה': '', 'הערות': 'משתמש בדיקה. אפשר לשנות "מזהה לקוח" ללקוח אמיתי כדי לראות את הפורטל כמוהו — ההזמנות לא יישלחו לפריוריטי' }]);
}

// ===================== תמונות ותיאורים מהאתר (WooCommerce) =====================

function nightlySiteSync() {
  try { syncSiteCatalog(); } catch (e) { log_('אתר', 'משיכה מהאתר נכשלה (הגשר ינסה מהמשרד): ' + e.message); }
}

/** מושך מהאתר תמונה, קישור, תיאור ומבצע לכל דגם. רץ כל לילה */
function syncSiteCatalog() {
  const base = String(setting_('אתר - כתובת') || '').replace(/\/$/, '');
  if (!base) return 0;
  const all = [];
  for (let page = 1; page <= 40; page++) {
    const res = UrlFetchApp.fetch(base + '/wp-json/wc/store/v1/products?per_page=100&page=' + page, { muteHttpExceptions: true, headers: { Accept: 'application/json' } });
    if (res.getResponseCode() !== 200) { if (page === 1) throw new Error('האתר החזיר ' + res.getResponseCode()); break; }
    const arr = JSON.parse(res.getContentText() || '[]');
    all.push.apply(all, arr);
    if (arr.length < 100) break;
  }
  return applySiteCatalog_(all);
}

function stripHtml_(h) { return String(h || '').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&#8211;/g, '–').replace(/&quot;/g, '"').replace(/\s+/g, ' ').trim(); }
function normName_(t) { return String(t || '').toLowerCase().replace(/[^֐-׿a-z0-9]+/g, ' ').trim(); }

/** מוצרי האתר: שומר אותם בלשונית "אתר_מוצרים" ומחבר תמונה/קישור/תיאור/מבצע למק"טים של פריוריטי (לפי מק"ט, תחילת מק"ט, או שם) */
function applySiteCatalog_(site) {
  const now = now_();
  const rows = site.filter(w => w && w.name).map(w => {
    const attrs = w.attributes || [];
    const terms = re => { const a = attrs.find(x => re.test(String(x.name || ''))); return a ? (a.terms || []).map(t => t.name || t).join(', ') : ''; };
    const cats = (w.categories || []).map(c => stripHtml_(c.name || c)).filter(Boolean);
    return {
      'מזהה': String(w.id || ''), 'שם': stripHtml_(w.name), 'מקט': String(w.sku || '').trim(), 'קישור': w.permalink || '',
      'תמונה': (w.images && w.images[0] && (w.images[0].thumbnail || w.images[0].src)) || '',
      'קטגוריות': cats.join(' | '), 'מבצע': (w.on_sale || cats.some(c => /מבצע/.test(c))) ? 'כן' : '',
      'במלאי באתר': w.is_in_stock === false ? 'לא' : 'כן', 'צבעים': terms(/צבע|color/i), 'מידות': terms(/מידה|size/i),
      'תיאור': stripHtml_(w.short_description || w.description).slice(0, 300), 'עודכן': now
    };
  });
  const bySku = {}, byName = {};
  rows.forEach(r => {
    const info = { img: r['תמונה'], link: r['קישור'], about: r['תיאור'], sale: r['מבצע'] === 'כן' };
    if (r['מקט']) bySku[r['מקט'].toUpperCase()] = info;
    byName[normName_(r['שם'])] = info;
  });
  const skus = Object.keys(bySku).sort((x, y) => y.length - x.length); // הארוך קודם
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  let matched = 0;
  try {
    if (rows.length) writeTable_(SH.SITE, rows);
    const prods = readTable_(SH.PRODUCTS);
    prods.forEach(p => {
      const sku = String(p['מקט'] || '').trim().toUpperCase();
      let info = bySku[sku];
      if (!info) { const k = skus.find(x => x.length >= 3 && sku.indexOf(x) === 0); if (k) info = bySku[k]; }
      if (!info) info = byName[normName_(p['דגם'])] || byName[normName_(p['תיאור'])];
      if (!info) return;
      matched++;
      p['תמונה'] = info.img; p['קישור באתר'] = info.link; p['תיאור באתר'] = info.about; p['מבצע'] = info.sale ? 'כן' : '';
    });
    writeTable_(SH.PRODUCTS, prods);
  } finally { lock.releaseLock(); }
  log_('אתר', 'מוצרים מהאתר: ' + rows.length + ', חוברו למק"טים: ' + matched);
  return matched;
}

/** מלאי מפריוריטי (מהגשר) */
function applyStock_(rows) {
  const m = {}; rows.forEach(r => { if (r && r.part) m[String(r.part)] = (m[String(r.part)] || 0) + Number(r.qty || 0); });
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const prods = readTable_(SH.PRODUCTS); const now = now_(); let n = 0;
    prods.forEach(p => { const k = String(p['מקט']); if (m[k] !== undefined) { p['מלאי'] = String(Math.round(m[k])); p['מלאי עודכן'] = now; n++; } });
    writeTable_(SH.PRODUCTS, prods);
    return n;
  } finally { lock.releaseLock(); }
}

/** מסגרת אשראי, אובליגו ותנאי תשלום מפריוריטי (מהגשר) */
function applyCredit_(rows) {
  const m = {}; rows.forEach(r => { if (r && r.cust) m[String(r.cust)] = r; });
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const custs = readTable_(SH.CUSTOMERS); const now = now_(); let n = 0;
    custs.forEach(c => {
      const r = m[String(c['מזהה'])]; if (!r) return;
      c['מסגרת אשראי'] = r.credit === undefined || r.credit === null ? '' : String(Number(r.credit) || 0);
      c['אובליגו'] = r.obligo === undefined || r.obligo === null ? '' : String(Number(r.obligo) || 0);
      c['תנאי תשלום פריוריטי'] = String(r.terms || ''); c['אשראי עודכן'] = now; n++;
    });
    writeTable_(SH.CUSTOMERS, custs);
    return n;
  } finally { lock.releaseLock(); }
}

const CATALOG_SKUS_ = {"625019":["ברמודה לייקרה צבעוני","קטלוג ברמודות",2],"623664":["ברמודה חגורה 6 כיסים","קטלוג ברמודות",3],"623671":["ברמודה גומי 6 כיסים","קטלוג ברמודות",4],"624937":["ברמודה דגמח לייקרה","קטלוג ברמודות",5],"624401":["ברמודה קומנדו-חגורה","קטלוג ברמודות",6],"625262":["ברמודה מתפרקת","קטלוג ברמודות",7],"623794":["דגמ\"ח 6 כיס חצי גומי","קטלוג דגמ\"חים",2],"623695":["דגמ\"ח 6 כיס חצי גומי","קטלוג דגמ\"חים",2],"623701":["דגמ\"ח 6 כיס חגורה","קטלוג דגמ\"חים",3],"623763":["דגמ\"ח 6 כיס חגורה","קטלוג דגמ\"חים",3],"624319":["דגמ\"ח 8 כיסים חגורה","קטלוג דגמ\"חים",4],"624326":["דגמ\"ח 8 כיסים חצי גומי","קטלוג דגמ\"חים",5],"624524":["דגמ\"ח ג’ינס ליקרה","קטלוג דגמ\"חים",6],"624449":["דגמ\"ח ג’ינס גומי","קטלוג דגמ\"חים",7],"624432":["דגמ\"ח ג’ינס חגורה","קטלוג דגמ\"חים",8],"624258":["דגמ\"ח פסים זוהרים","קטלוג דגמ\"חים",9],"624272":["דגמ\"ח קומנדו גומי","קטלוג דגמ\"חים",10],"624265":["דגמ\"ח קומנדו חגורה","קטלוג דגמ\"חים",11],"624821":["דגמ\"ח סהרה – יס\"מ","קטלוג דגמ\"חים",12],"624623":["מכנס דגמ\"ח פרימיום","קטלוג דגמ\"חים",13],"624807":["מכנס דגמח ברכיות","קטלוג דגמ\"חים",14],"623657":["דגמ\"ח עבודה קרגו","קטלוג דגמ\"חים",15],"623619":["דגמ\"ח סנפלינג 7 כיס","קטלוג דגמ\"חים",16],"624944":["דגמ\"ח לייקרה מדוגם","קטלוג דגמ\"חים",17],"696003":["נעל בטיחות CARGO S3","קטלוג בטיחות וזוהרים",2],"695011":["נעל בלנסטון גבר דגם 910","קטלוג בטיחות וזוהרים",4],"640197":["מעיל זוהר 4 ב 1","קטלוג בטיחות וזוהרים",5],"641408":["מעיל מע\"צ","קטלוג בטיחות וזוהרים",6],"640111":["מעיל פסים זוהרים","קטלוג בטיחות וזוהרים",7],"641552":["וסט זוהר","קטלוג בטיחות וזוהרים",8],"641507":["אפוד מנהל זוהר","קטלוג בטיחות וזוהרים",9],"614303":["דרייפיט קצר פס זוהר","קטלוג בטיחות וזוהרים",11],"614310":["דרייפיט ארוך פס זוהר","קטלוג בטיחות וזוהרים",12],"616574":["כותנה גבר פס זוהר","קטלוג בטיחות וזוהרים",13],"640326":["פוטר פולו פסים זוהרים","קטלוג בטיחות וזוהרים",14],"670101":["אוברול סרבל פס זוהר","קטלוג בטיחות וזוהרים",15],"680049":["כובע ביטחון /אזרח חמוש","קטלוג בטיחות וזוהרים",16],"695048":["טייגר זיפר S3 048","קטלוג נעליים",2],"695034":["נעל זמורה פרו CORDURA S3 034","קטלוג נעליים",3],"695044":["נעל זמורה קוולאר waterproof 044","קטלוג נעליים",4],"695036":["נעל קור קיצוני S3 036","קטלוג נעליים",5],"695047":["מגף דינמיק קומפוזיט קוולאר S3 047","קטלוג נעליים",6],"695042":["מגף ביונד פול גרין S3 042","קטלוג נעליים",7],"695043":["מגף בטיחות קוולאר S3 043","קטלוג נעליים",8],"695046":["מגף ספיד פול גרין 02 046","קטלוג נעליים",9],"695039":["מגף קרגו בייסיק צ'לסי S3 039","קטלוג נעליים",10],"695040":["נעל קרגו בייסיק S3 040","קטלוג נעליים",11],"698004":["זוג רפידות גמישות Cargo","קטלוג נעליים",12],"670037":["גרבי צבא","קטלוג נעליים",13],"616307":["חולצה טקטית G2","קטלוג טקטי",2],"624234":["מכנס טקטי G2","קטלוג טקטי",3],"630136":["חליפה טקטית G3","קטלוג טקטי",4],"630143":["חליפה טקטית G3","קטלוג טקטי",4],"630174":["חולצת סקיוריטי","קטלוג טקטי",5],"630181":["מכנס סקיוריטי","קטלוג טקטי",6],"616109":["חולצה פולו דרייפיט טקטי","קטלוג טקטי",7],"640203":["פליז קומבט טקטי","קטלוג טקטי",8],"641132":["ג'קט פליז טקטי","קטלוג טקטי",9],"641293":["פליז בייסיק","קטלוג טקטי",10],"641149":["פליז דו צדדי","קטלוג טקטי",11],"640241":["סופטשל טקטי","קטלוג טקטי",12],"640074":["סופטשל טקטי עם כותפות","קטלוג טקטי",13],"640234":["סופטשל צבאי עם כותפות","קטלוג טקטי",14],"640029":["סופטשל נגד מים","קטלוג טקטי",15],"640104":["סופטשל פרווה וכובע","קטלוג טקטי",16],"640081":["מעיל דובון","קטלוג טקטי",17],"630204":["מעיל טקטי F7","קטלוג טקטי",18],"630198":["מעיל טקטי רוכסנים UA","קטלוג טקטי",19],"640296":["מעיל מנהטן","קטלוג טקטי",20],"625279":["מכנס טקטי הייקינג","קטלוג טקטי",22],"625231":["מכנס טקטי קומנדו -חגורה","קטלוג טקטי",23],"625255":["מכנס טקטי חבלה -גומי","קטלוג טקטי",24],"630051":["מכנס טקטי אנדר ארמור","קטלוג טקטי",25],"630075":["חולצה טקטית אנדר ארמור","קטלוג טקטי",26],"670118":["חולצה טי שירט","קטלוג טקטי",27],"641651":["מכנס טרמי 100%כותנה","קטלוג טקטי",28],"641569":["חולצה טרמית 100%כותנה","קטלוג טקטי",29],"670092":["זוג בוקסר גומי","קטלוג טקטי",30],"680056":["כובע טקטי","קטלוג טקטי",32],"630211":["מסיכה טקטית פנים","קטלוג טקטי",33],"630129":["וסט טקטי","קטלוג טקטי",34],"630099":["חגורה טקטית","קטלוג טקטי",35],"624778":["כפפות טקטיות","קטלוג טקטי",36],"670125":["תיק טקטי","קטלוג טקטי",37],"670156":["תיק טקטי","קטלוג טקטי",38],"616598":["מגנים לחליפה טקטית","קטלוג טקטי",39],"625286":["מגנים רובוקופ","קטלוג טקטי",40],"670149":["שלוקר","קטלוג טקטי",41],"683118":["זוג כותפות","קטלוג טקטי",42],"695025":["נעל VENGEANCE SR 6 ALTAMA","קטלוג טקטי",43],"695020":["נעל VENGEANCE SR 8 ALTAMA","קטלוג טקטי",44],"695026":["נעל ABOOTABAD TRAIL ALTAMA","קטלוג טקטי",45],"695024":["נעל טקטית HAIX EAGLE","קטלוג טקטי",46],"695037":["נעל JCBדגם S3 GLIDE","קטלוג טקטי",49],"630167":["חליפה טקטית G5","קטלוג טקטי",50],"630150":["חליפה טקטית G5","קטלוג טקטי",50],"640036":["עליונית פוטר","קטלוג חורף",2],"640067":["עליונית פוטר פולו","קטלוג חורף",3],"640043":["עליונית פוטר קנגרו","קטלוג חורף",4],"640050":["עליונית פוטר רוכסן","קטלוג חורף",5],"640159":["עליונית פוטר רוכסן","קטלוג חורף",6],"624753":["מכנס פוטר","קטלוג חורף",7],"670033":["חם צוואר","קטלוג חורף",12],"641156":["מעיל מוסד","קטלוג חורף",28],"641521":["וסט דו צדדי","קטלוג חורף",29],"641538":["וסט צלמים","קטלוג חורף",30],"640180":["חרמונית רוכסנים","קטלוג חורף",31],"640173":["חרמונית כיסים","קטלוג חורף",32],"616130":["חולצת פולו לקוסט","קטלוג חורף",36],"616284":["טי שירט 100%כותנה","קטלוג חורף",38],"616611":["טי שירט קפוצ’ון גבר","קטלוג חורף",39],"616321":["טי שירט דריי פיט","קטלוג חורף",40],"640272":["מעיל מגנום","קטלוג חורף",45],"640265":["מעיל נובלו","קטלוג חורף",46],"640227":["מעיל הדבקה","קטלוג חורף",47],"640135":["עליונית פוטר","קטלוג כל הפריטים",6],"624722":["מכנס דריל צינו 150","קטלוג כל הפריטים",37],"623718":["מכנס דריל צינו 150","קטלוג כל הפריטים",37],"624678":["מכנס דריל 5 כיסים","קטלוג כל הפריטים",38],"623633":["מכנס דריל 5 כיסים","קטלוג כל הפריטים",38],"623244":["מכנס אלגנט פלטיניום","קטלוג כל הפריטים",39],"624746":["מכנס ברלינגטון","קטלוג כל הפריטים",40],"624838":["מכנס גינס ייבוא","קטלוג כל הפריטים",41],"620014":["מכנס גינס ייבוא","קטלוג כל הפריטים",41],"625330":["בנאים ברכיות טיטניום","קטלוג כל הפריטים",56],"650042":["מכנס דגמ\"ח ילדים","קטלוג כל הפריטים",62],"650028":["מכנס דריל ילדים 5 כיס","קטלוג כל הפריטים",63],"650035":["מכנס דריל ילדים צינו","קטלוג כל הפריטים",64],"616291":["טריקו ניקי עם כיס ש .ארוך","קטלוג כל הפריטים",91],"616239":["חולצה טריקו ניקי","קטלוג כל הפריטים",92],"616260":["חולצה טריקו ניקי עם כיס","קטלוג כל הפריטים",93],"616185":["לקוסט T/Cפולו ש .קצר כיס","קטלוג כל הפריטים",95],"616345":["חולצה דריי פיט פולו ש.ארוך","קטלוג כל הפריטים",96],"616253":["חולצה דריי פיט ניקי קצרה","קטלוג כל הפריטים",98],"615898":["מכופתרת משבצות כיס ש.ארוך","קטלוג כל הפריטים",100],"616758":["T/Cדיאולן שרוול ארוך מכופתרת","קטלוג כל הפריטים",101],"616147":["T/Cדיאולן שרוול קצר","קטלוג כל הפריטים",102],"616710":["מכופתרת אוקספורד ש .ארוך","קטלוג כל הפריטים",103],"616727":["חולצת אוקספורד גברים ש.ק","קטלוג כל הפריטים",104],"616222":["חולצת פלנל 2 כיסים","קטלוג כל הפריטים",105]};

/** מק"טים שמופיעים בקטלוגים ולא קיימים בפריוריטי → מייל (רק כשהרשימה משתנה). רץ כל לילה, ואפשר גם ידנית */
function catalogGapReport(force) {
  const prods = readTable_(SH.PRODUCTS).filter(p => String(p['מקט']).indexOf('DEMO-') !== 0);
  if (!prods.length) { log_('קטלוג', 'אין עדיין מוצרים מפריוריטי — דוח הפערים יחכה לסנכרון'); return null; }
  const have = {}; prods.forEach(p => { const m = String(p['מקט']).match(/^(\d{5,7})/); if (m) have[m[1]] = 1; else have[String(p['מקט'])] = 1; });
  const missing = Object.keys(CATALOG_SKUS_).filter(k => !have[k]).sort();
  const sig = missing.join(',');
  const props = PropertiesService.getScriptProperties();
  if (force !== true && props.getProperty('CAT_GAP_SIG') === sig) return missing;
  props.setProperty('CAT_GAP_SIG', sig);
  const to = String(setting_('פערי קטלוג - מיילים') || '').trim() || ownerEmails_();
  if (to) MailApp.sendEmail({ to: to, subject: missing.length ? '📋 ' + missing.length + ' מק"טים בקטלוגים שלא קיימים בפריוריטי' : '✓ כל המק"טים בקטלוגים קיימים בפריוריטי', name: 'CARGO פורטל',
    htmlBody: wrapEmail_('פערים בין הקטלוגים לפריוריטי', missing.length ? '<p>הפריטים האלה מופיעים בקטלוגים, אבל אין להם מק"ט בפריוריטי — לקוחות לא יוכלו להזמין אותם מהפורטל:</p>' +
      '<table style="border-collapse:collapse;font-size:14px">' + '<tr style="background:#f6f6f6"><th style="padding:6px 10px">מק"ט</th><th style="padding:6px 10px">פריט</th><th style="padding:6px 10px">קטלוג / עמוד</th></tr>' +
      missing.map(k => '<tr><td style="padding:5px 10px"><b>' + k + '</b></td><td style="padding:5px 10px">' + esc_(CATALOG_SKUS_[k][0]) + '</td><td style="padding:5px 10px;color:#666">' + esc_(CATALOG_SKUS_[k][1]) + ' · עמ\' ' + CATALOG_SKUS_[k][2] + '</td></tr>').join('') + '</table>' : '<p>כל המק"טים שבקטלוגים נמצאו בפריוריטי.</p>') });
  log_('קטלוג', 'דוח פערים: ' + missing.length);
  return missing;
}

// ===================== ניטור אתר: התראה כשהאתר נופל =====================

/** רץ כל 15 דקות (וגם הגשר מדווח מהמשרד) */
function checkSiteUp() {
  const base = String(setting_('אתר - כתובת') || '').replace(/\/$/, '');
  if (!base) return;
  let ok = false, info = '';
  for (let i = 0; i < 2 && !ok; i++) { // בדיקה כפולה — כדי לא להתריע על תקלה של שנייה
    try {
      const r = UrlFetchApp.fetch(base + '/', { muteHttpExceptions: true, followRedirects: true, headers: { 'Cache-Control': 'no-cache' } });
      const code = r.getResponseCode(), body = r.getContentText().slice(0, 4000);
      ok = code < 500 && !/Error establishing a database connection|Database Error/i.test(body);
      info = 'HTTP ' + code + (/database/i.test(body) ? ' — שגיאת מסד נתונים' : '');
    } catch (e) { info = e.message; }
    if (!ok && i === 0) Utilities.sleep(20000);
  }
  siteStatus_(ok, info, 'גוגל');
  // האתר עובד ועוד אין אצלנו מוצרים מהאתר → סנכרון ראשון
  if (ok && !readTable_(SH.SITE).length) { try { syncSiteCatalog(); } catch (e) { log_('אתר', 'סנכרון ראשון נכשל: ' + e.message); } }
}

/** שומר מצב ושולח מייל רק כשהמצב משתנה: נפל / חזר */
function siteStatus_(ok, info, source) {
  const props = PropertiesService.getScriptProperties();
  const downSince = props.getProperty('SITE_DOWN_SINCE');
  const to = String(setting_('ניטור אתר - מיילים') || '').trim() || ownerEmails_();
  const site = setting_('אתר - כתובת');
  if (!ok && !downSince) {
    props.setProperty('SITE_DOWN_SINCE', now_());
    log_('אתר', 'האתר נפל: ' + info + ' (' + source + ')');
    if (to) MailApp.sendEmail({ to: to, subject: '🔴 האתר נפל — ' + site, name: 'CARGO ניטור',
      htmlBody: wrapEmail_('האתר לא עובד עכשיו', '<p>' + esc_(site) + ' לא עונה כמו שצריך (' + esc_(info) + '), נכון ל-' + now_() + '.</p><p>לקוחות לא יכולים לקנות באתר כרגע.</p><p><b>מה לעשות:</b> לפנות ל-uPress (תמיכה) ולבקש לבדוק את השרת ואת מסד הנתונים, ולעדכן את אילן.</p><p>נשלח מייל נוסף כשהאתר יחזור.</p>') });
  } else if (ok && downSince) {
    props.deleteProperty('SITE_DOWN_SINCE');
    // האתר חזר → מושכים מיד את כל הפריטים, התמונות, התיאורים והמבצעים לפורטל
    try { const n = syncSiteCatalog(); log_('אתר', 'סנכרון אחרי חזרת האתר: ' + n + ' מוצרים'); } catch (e) { log_('אתר', 'סנכרון אחרי חזרה נכשל: ' + e.message); }
    log_('אתר', 'האתר חזר (היה למטה מ-' + downSince + ')');
    if (to) MailApp.sendEmail({ to: to, subject: '🟢 האתר חזר לעבוד — ' + site, name: 'CARGO ניטור',
      htmlBody: wrapEmail_('האתר חזר', '<p>' + esc_(site) + ' עובד שוב, נכון ל-' + now_() + '.</p><p>הוא היה למטה מ-' + esc_(downSince) + '.</p>') });
  }
  return { down: !ok, since: props.getProperty('SITE_DOWN_SINCE') || '' };
}

// ===================== גשר פריוריטי (תוכנה במחשב במשרד) =====================

/** מריצים פעם אחת מהעורך: יוצר מפתח לגשר ומציג אותו ביומן ההרצה. את המפתח מדביקים בהתקנת הגשר */
function createBridgeKey() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('BRIDGE_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
    props.setProperty('BRIDGE_KEY', key);
  }
  Logger.log('מפתח הגשר (העתיקו אותו להתקנת הגשר): ' + key);
  return key;
}

/** כל הבקשות מתוכנת הגשר */
function bridge_(req) {
  try {
    const props = PropertiesService.getScriptProperties();
    const key = props.getProperty('BRIDGE_KEY');
    if (!key) return { ok: false, error: 'הגשר לא הוגדר — הריצו createBridgeKey בעורך' };
    if (String(req.key || '') !== key) return { ok: false, error: 'מפתח גשר שגוי' };
    const d = req.data || {};
    switch (req.action) {
      case 'bridgeConfig': {
        props.setProperty('BRIDGE_LAST', now_());
        props.setProperty('BRIDGE_INFO', String(d.host || '') + ' v' + String(d.version || ''));
        const full = props.getProperty('BRIDGE_FULL') === '1';
        if (full) props.deleteProperty('BRIDGE_FULL');
        const codes = agentCodes_();
        const custIds = readTable_(SH.CUSTOMERS).filter(c => codes.indexOf(String(c['קבוצת סוכן'])) > -1).map(c => String(c['מזהה']));
        return { ok: true, data: { agents: codes, fields: PRIORITY_FIELDS, active: isPriorityOn_(),
          historyFrom: setting_('פריוריטי - היסטוריה מתאריך') || '2024-01-01', lastSync: setting_('פריוריטי - משיכה אחרונה'),
          fullRequested: full, custIds: custIds, stockSources: String(setting_('פריוריטי - מלאי') || ''), creditFields: String(setting_('פריוריטי - שדות אשראי') || ''), site: String(setting_('אתר - כתובת') || ''), debtSources: String(setting_('פריוריטי - חובות') || '') } };
      }
      case 'bridgeCustomers': return { ok: true, data: { saved: applyPriorityCustomers_(d.rows || []) } };
      case 'bridgeParts': return { ok: true, data: { saved: applyPriorityParts_(d.rows || []) } };
      case 'bridgeOrders': {
        const n = ingestPriorityOrders_(d.rows || []);
        if (d.final) { setSetting_('פריוריטי - משיכה אחרונה', now_()); log_('גשר', 'משיכת הזמנות הסתיימה: ' + (d.total || n) + ' הזמנות מאז ' + (d.since || '')); }
        return { ok: true, data: { saved: n } };
      }
      case 'bridgePending': {
        if (!isPriorityOn_()) return { ok: true, data: [] };
        const lock = LockService.getScriptLock(); lock.waitLock(30000);
        try {
          const out = [];
          readTable_(SH.ORDERS).forEach((o, i) => {
            if (o['מספר בפריוריטי']) return;
            const st = o['סטטוס פריוריטי'];
            // הגשר לקח את ההזמנה ולא החזיר תשובה תוך 30 דקות: אולי נכנסה ואולי לא — לא שולחים שוב לבד, מבקשים לבדוק
            if (st === 'בשליחה') {
              if (o['נשלח לגשר'] && minutesSince_(o['נשלח לגשר']) > 30) {
                const msg = 'הגשר לא החזיר תשובה — לבדוק בפריוריטי אם ההזמנה נקלטה' + (String(setting_('פריוריטי - שדה אסמכתא') || '').trim() ? ' (לחפש אסמכתא ' + o['מזהה'] + ')' : '') + ', ורק אם לא — "שלח שוב"';
                updateRow_(SH.ORDERS, i, { 'סטטוס פריוריטי': 'נכשל', 'שגיאה': msg });
                notifyOrderFailed_(o, msg);
              }
              return;
            }
            if (st !== 'ממתין' && st !== 'ממתין לפתיחת לקוח') return;
            const b = buildPriorityOrder_(o);
            if (b.wait) {
              if (st !== b.wait) { updateRow_(SH.ORDERS, i, { 'סטטוס פריוריטי': b.wait, 'שגיאה': 'הלקוח עוד לא נפתח בפריוריטי — ההזמנה תישלח לבד אחרי שהמשרד יפתח אותו' }); notifyOrderFailed_(o, 'הלקוח עוד לא נפתח בפריוריטי. ההזמנה ממתינה ותישלח לבד ברגע שהלקוח ייפתח (אותו שם בדיוק) ויגיע לגיליון מהסנכרון'); }
              return;
            }
            if (b.error) { updateRow_(SH.ORDERS, i, { 'סטטוס פריוריטי': 'נכשל', 'שגיאה': b.error }); notifyOrderFailed_(o, b.error); return; }
            // מסמנים "בשליחה" (עם שעה) כדי שהזמנה לא תישלח פעמיים
            updateRow_(SH.ORDERS, i, { 'סטטוס פריוריטי': 'בשליחה', 'שגיאה': '', 'נשלח לגשר': now_() });
            out.push({ orderId: o['מזהה'], body: b.body });
          });
          return { ok: true, data: out };
        } finally { lock.releaseLock(); }
      }
      case 'bridgeResult': {
        if (d.number) {
          markOrder_(d.orderId, { 'סטטוס פריוריטי': 'נשלח', 'מספר בפריוריטי': d.number, 'שגיאה': '' });
          log_('פריוריטי', 'הזמנה ' + d.orderId + ' → ' + d.number + ' (גשר)');
          onOrderAccepted_(d.orderId, d.number);
        } else {
          markOrder_(d.orderId, { 'סטטוס פריוריטי': 'נכשל', 'שגיאה': String(d.error || 'שגיאה לא ידועה').slice(0, 300) });
          log_('פריוריטי', 'נכשל ' + d.orderId + ' (גשר): ' + d.error);
          const fo = readTable_(SH.ORDERS).find(o => o['מזהה'] === d.orderId);
          if (fo) notifyOrderFailed_(fo, String(d.error || 'שגיאה לא ידועה'));
        }
        return { ok: true };
      }
      case 'bridgeSiteStatus': return { ok: true, data: siteStatus_(!!d.ok, String(d.info || ''), 'גשר') };
      case 'bridgeStock': return { ok: true, data: { saved: applyStock_(d.rows || []) } };
      case 'bridgeCredit': return { ok: true, data: { saved: applyCredit_(d.rows || []) } };
      case 'bridgeSite': return { ok: true, data: { matched: applySiteCatalog_(d.rows || []) } };
      case 'bridgeDebts': return { ok: true, data: { saved: applyDebts_(d.rows || [], !!d.final) } };
      case 'bridgeLog': log_('גשר', String(d.text || '').slice(0, 500)); return { ok: true };
      default: return { ok: false, error: 'פעולת גשר לא מוכרת' };
    }
  } catch (err) {
    log_('שגיאה', 'גשר ' + req.action + ': ' + err.message);
    serverError_('גשר', req.action, err);
    return { ok: false, error: err.message };
  }
}

function setSetting_(key, value) {
  const sh = sheet_(SH.SETTINGS);
  const vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).trim() === key) { sh.getRange(i + 2, 2).setNumberFormat('@').setValue(value); SETTINGS_CACHE_ = null; return; }
  sh.appendRow([key, value, '']); SETTINGS_CACHE_ = null;
}

/**
 * ניתוח לפי קבוצות סוכן (10 / 20) מנתוני פריוריטי.
 * לקבוצה 20 — השוואה לפני/אחרי תאריך ההעברה: ממוצע חודשי ומספר מוצרים שונים לכל לקוח.
 */
function agentGroups_(from, to) {
  const orders = readTable_(SH.P_ORDERS);
  const lines = readTable_(SH.P_LINES);
  if (!orders.length) return null;
  const transfer = setting_('קבוצה 20 - תאריך העברה');
  // הקבוצה נקבעת לפי הסוכן של הלקוח היום (כך שגם הזמנות של לקוחות 20 מלפני ההעברה נספרות כ"לפני")
  const grp = {};
  readTable_(SH.CUSTOMERS).forEach(c => { if (c['קבוצת סוכן']) grp[String(c['מזהה'])] = String(c['קבוצת סוכן']); });
  const gOf = r => grp[String(r['מזהה לקוח'])] || String(r['קוד סוכן']);
  const groups = agentCodes_().map(code => {
    const os = orders.filter(o => gOf(o) === code);
    const ls = lines.filter(l => gOf(l) === code);
    const inR = r => r['תאריך'] >= from && r['תאריך'] <= to;
    const rOs = os.filter(inR), rLs = ls.filter(inR);
    const custs = {};
    os.forEach(o => custs[String(o['מזהה לקוח'])] = o['שם לקוח']);
    const activeInRange = {};
    rOs.forEach(o => activeInRange[String(o['מזהה לקוח'])] = 1);

    // מגמה חודשית — 12 החודשים האחרונים
    const months = {};
    os.forEach(o => { const m = o['תאריך'].slice(0, 7); months[m] = (months[m] || 0) + Number(o['סכום'] || 0); });
    const monthKeys = Object.keys(months).sort().slice(-12);

    // לפני/אחרי ההעברה (רלוונטי בעיקר ל-20)
    let perCustomer = [];
    if (transfer) {
      const firstDate = os.map(o => o['תאריך']).sort()[0] || transfer;
      const monthsBetween = (a, b) => Math.max(1, (parseDate_(b) - parseDate_(a)) / (30.44 * 86400000));
      const mBefore = monthsBetween(firstDate < transfer ? firstDate : transfer, transfer);
      const mAfter = monthsBetween(transfer, today_());
      const oBy = {}, lBy = {};
      os.forEach(o => (oBy[String(o['מזהה לקוח'])] = oBy[String(o['מזהה לקוח'])] || []).push(o));
      ls.forEach(l => (lBy[String(l['מזהה לקוח'])] = lBy[String(l['מזהה לקוח'])] || []).push(l));
      perCustomer = Object.keys(custs).map(id => {
        const co = oBy[id] || [];
        const cl = lBy[id] || [];
        const bS = co.filter(o => o['תאריך'] < transfer).reduce((s, o) => s + Number(o['סכום'] || 0), 0);
        const aS = co.filter(o => o['תאריך'] >= transfer).reduce((s, o) => s + Number(o['סכום'] || 0), 0);
        const skus = arr => { const m = {}; arr.forEach(l => m[l['מקט']] = 1); return Object.keys(m).length; };
        const before = Math.round(bS / mBefore), after = Math.round(aS / mAfter);
        return { id: id, name: custs[id], before: before, after: after,
          change: before ? Math.round((after - before) / before * 100) : (after ? 100 : 0),
          skusBefore: skus(cl.filter(l => l['תאריך'] < transfer)), skusAfter: skus(cl.filter(l => l['תאריך'] >= transfer)),
          lastOrder: co.map(o => o['תאריך']).sort().pop() || '' };
      }).sort((a, b) => a.change - b.change);
    }
    return {
      code: code,
      name: setting_('קבוצה ' + code + ' - שם') || ('סוכן ' + code),
      customers: Object.keys(custs).length,
      activeCustomers: Object.keys(activeInRange).length,
      orders: rOs.length,
      sum: rOs.reduce((s, o) => s + Number(o['סכום'] || 0), 0),
      skusPerCustomer: (function () {
        const n = Object.keys(activeInRange).length; if (!n) return 0;
        const pairs = {}; rLs.forEach(l => pairs[String(l['מזהה לקוח']) + '|' + l['מקט']] = 1);
        return Math.round(Object.keys(pairs).length / n * 10) / 10;
      })(),
      monthly: monthKeys.map(m => ({ month: m, sum: Math.round(months[m]) })),
      perCustomer: perCustomer
    };
  });
  return { transfer: transfer, groups: groups, lastSync: setting_('פריוריטי - משיכה אחרונה'), bridgeLast: PropertiesService.getScriptProperties().getProperty('BRIDGE_LAST') || '' };
}



function fetchAll_(form, select, filter) {
  let all = [], skip = 0;
  while (skip < 20000) {
    const res = priorityFetch_('get', form + '?$select=' + select + (filter ? '&$filter=' + encodeURIComponent(filter) : '') + '&$top=500&$skip=' + skip);
    const v = res.value || [];
    all = all.concat(v);
    if (v.length < 500) break;
    skip += 500;
  }
  return all;
}

/**
 * אבחון החיבור לפריוריטי — בודק כל שדה שהאפליקציה צריכה, וכותב תוצאה ללשונית "יומן".
 * לא משנה שום דבר בפריוריטי (קריאה בלבד).
 */
function priorityDiagnose() {
  const F = PRIORITY_FIELDS;
  const agents = agentCodes_();
  const tests = [
    ['חיבור בסיסי', F.customersForm + '?$top=1&$select=CUSTNAME,CUSTDES'],
    ['לקוחות + סוכן', F.customersForm + '?$top=3&$select=' + F.custSelect + '&$filter=' + encodeURIComponent(agents.map(a => F.custAgent + " eq '" + a + "'").join(' or '))],
    ['ספירת לקוחות סוכן ' + agents[0], F.customersForm + '?$select=CUSTNAME&$top=1000&$filter=' + encodeURIComponent(F.custAgent + " eq '" + agents[0] + "'")],
    ['מוצרים', F.partsForm + '?$top=3&$select=' + F.partSelect],
    ['הזמנות + סוכן + סכום', F.ordersForm + '?$top=3&$select=' + [F.orderNumber, F.orderDate, F.orderAgent, F.orderCust, F.orderCustName, F.orderTotal, F.orderStatus].join(',') + '&$filter=' + encodeURIComponent(agents.map(a => F.orderAgent + " eq '" + a + "'").join(' or '))],
    ['שורות הזמנה', F.ordersForm + '?$top=1&$select=' + F.orderNumber + '&$expand=' + encodeURIComponent(F.orderItemsSub + '($select=' + [F.itemPart, F.itemDesc, F.itemQty, F.itemPrice].join(',') + ')')]
  ];
  const results = [];
  tests.forEach(t => {
    try {
      const res = priorityFetch_('get', t[1]);
      const v = res.value || [];
      const sample = v.length ? JSON.stringify(v[0]).slice(0, 220) : 'אין רשומות';
      results.push('✔ ' + t[0] + ' (' + v.length + '): ' + sample);
    } catch (e) {
      results.push('✘ ' + t[0] + ': ' + e.message);
    }
  });
  results.forEach(r => log_('אבחון פריוריטי', r));
  Logger.log(results.join('\n'));
  return results;
}

/** בדיקת חיבור — הריצו מהעורך */
function testPriorityConnection() {
  const res = priorityFetch_('get', PRIORITY_FIELDS.customersForm + '?$top=1&$select=CUSTNAME,CUSTDES');
  Logger.log('החיבור עובד ✔ לקוח לדוגמה: ' + JSON.stringify(res.value));
}

/** שמירת סיסמת פריוריטי בצורה מאובטחת — עורכים את הטקסט, מריצים פעם אחת, ואז מוחקים את הסיסמה מהקוד */
function setPriorityPassword() {
  const PASSWORD = 'הסיסמה_כאן';
  PropertiesService.getScriptProperties().setProperty('PRIORITY_PASSWORD', PASSWORD);
  Logger.log('נשמר. עכשיו מחקו את הסיסמה מהשורה למעלה ושמרו.');
}

// ===================== ניטור שגיאות =====================
// כל תקלה באפליקציה, בפורטל או בשרת נרשמת בלשונית "שגיאות" ונשלח מייל התראה.
// אותה שגיאה — מייל אחד ל-6 שעות. עד 20 מיילים ביום, כדי לא להציף.

function errorSheet_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SH.ERRORS);
  if (!sh) {
    sh = ss.insertSheet(SH.ERRORS);
    const h = HEADERS[SH.ERRORS];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#952f33').setFontColor('#ffffff');
    sh.setFrozenRows(1); sh.setRightToLeft(true);
  }
  return sh;
}

function errorRow_(r) {
  const h = HEADERS[SH.ERRORS];
  const sh = errorSheet_();
  // כטקסט בלבד — כדי שהודעה שמתחילה ב-= לא תהפוך לנוסחה בגיליון
  sh.getRange(sh.getLastRow() + 1, 1, 1, h.length).setNumberFormat('@').setValues([h.map(k => String(r[k] === undefined || r[k] === null ? '' : r[k]).slice(0, 2000))]);
}

/** שגיאה שהגיעה מהטלפון / מהדפדפן (בלי צורך בכניסה). מוגבל ל-60 דיווחים בשעה */
function clientError_(d) {
  try {
    const cache = CacheService.getScriptCache();
    const n = Number(cache.get('ce_hour') || 0);
    if (n >= 60) return { ok: true, skipped: true };
    cache.put('ce_hour', String(n + 1), 3600);
    const row = { 'זמן': now_(), 'מקור': 'מכשיר', 'אפליקציה': d.app, 'סוג': d.kind, 'משתמש': d.user, 'מסך': d.screen, 'הודעה': d.msg,
      'פרטים': d.detail, 'מכשיר': d.ua, 'מחובר לאינטרנט': d.online, 'גרסה': d.ver };
    errorRow_(row);
    alertError_(row);
    return { ok: true };
  } catch (e) { return { ok: false, error: e.message }; }
}

/** שגיאה בשרת. שגיאות שאנחנו זורקים בעברית הן בדיקות (למשל "חסר שם לקוח") — לא תקלה, לא מתריעים.
    שגיאות מערכת (TypeError, Exception של גוגל וכו') — מתריעים גם אם ההודעה בעברית */
function serverError_(app, action, err) {
  try {
    const msg = String((err && err.message) || err);
    const ours = (!err || !err.name || err.name === 'Error') && /[֐-׿]/.test(msg);
    if (ours && !/^פריוריטי \d{3}/.test(msg)) return;
    const row = { 'זמן': now_(), 'מקור': 'שרת', 'אפליקציה': app, 'סוג': 'שגיאת שרת', 'משתמש': '', 'מסך': action, 'הודעה': msg, 'פרטים': (err && err.stack) || '' };
    errorRow_(row);
    alertError_(row);
    sentryEvent_(row, err);
  } catch (e) {}
}

function alertError_(r) {
  const cache = CacheService.getScriptCache();
  const key = 'ea_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, r['אפליקציה'] + '|' + r['סוג'] + '|' + String(r['הודעה']).slice(0, 200))).slice(0, 22);
  if (cache.get(key)) return;
  const dayKey = 'ea_day_' + today_();
  const sent = Number(cache.get(dayKey) || 0);
  if (sent >= 20) return;
  let to = String(setting_('ניטור שגיאות - מיילים') || '').trim();
  if (!to) { try { to = Session.getEffectiveUser().getEmail(); } catch (e) {} }
  if (!to) return;
  cache.put(key, '1', 21600);
  cache.put(dayKey, String(sent + 1), 86400);
  const row = (k, v) => v ? '<tr><td style="color:#666;padding:3px 12px 3px 0;vertical-align:top">' + k + '</td><td>' + esc_(v) + '</td></tr>' : '';
  MailApp.sendEmail({ to: to, name: 'CARGO ניטור', subject: '🐞 תקלה ב' + r['אפליקציה'] + ' — ' + String(r['הודעה']).slice(0, 70),
    htmlBody: wrapEmail_('משהו נשבר ב' + r['אפליקציה'],
      '<table style="border-collapse:collapse;font-size:14px">' + row('מתי', r['זמן']) + row('איפה', r['מקור'] + (r['מסך'] ? ' · ' + r['מסך'] : '')) + row('מי', r['משתמש']) +
      row('סוג', r['סוג']) + row('הודעה', r['הודעה']) + row('אינטרנט', r['מחובר לאינטרנט']) + row('מכשיר', r['מכשיר']) + '</table>' +
      (r['פרטים'] ? '<pre dir="ltr" style="background:#f6f6f6;padding:8px;font-size:12px;white-space:pre-wrap">' + esc_(String(r['פרטים']).slice(0, 1500)) + '</pre>' : '') +
      '<p style="color:#666;font-size:13px">כל השגיאות נרשמות בלשונית "שגיאות" בגיליון. על אותה שגיאה לא יישלח מייל נוסף ב-6 השעות הקרובות.</p>') });
}

/** שולח שגיאת שרת ל-Sentry (פרויקט cargo-field) */
function sentryEvent_(r, err) {
  try {
    const dsn = String(setting_('Sentry - DSN') || '').trim();
    const m = dsn.match(/^https:\/\/([^@]+)@([^/]+)\/(\d+)$/); if (!m) return;
    const id = Utilities.getUuid().replace(/-/g, '');
    const ev = { event_id: id, timestamp: Date.now() / 1000, platform: 'javascript', level: 'error', environment: 'production', server_name: 'google-apps-script',
      release: 'cargo-field@server', logger: 'apps-script',
      exception: { values: [{ type: (err && err.name) || 'Error', value: String(r['הודעה']).slice(0, 500) }] },
      tags: { app: r['אפליקציה'], source: 'server', action: r['מסך'] || '' },
      extra: { stack: String(r['פרטים'] || '').slice(0, 3000) } };
    const body = JSON.stringify({ event_id: id, sent_at: new Date().toISOString() }) + '\n' + JSON.stringify({ type: 'event' }) + '\n' + JSON.stringify(ev);
    UrlFetchApp.fetch('https://' + m[2] + '/api/' + m[3] + '/envelope/?sentry_key=' + m[1] + '&sentry_version=7',
      { method: 'post', contentType: 'application/x-sentry-envelope', payload: body, muteHttpExceptions: true });
  } catch (e) {}
}

/** בריאות המערכת — לכרטיס בלוח המעקב */
function inWorkHours_() {
  const day = Number(Utilities.formatDate(new Date(), TZ, 'u')); // 1=שני ... 7=ראשון
  const hour = Number(Utilities.formatDate(new Date(), TZ, 'H'));
  return (day === 7 || day <= 4) && hour >= 9 && hour < 18;
}
function lastPingWithLocation_() {
  const sh = sheet_(SH.PINGS); const last = sh.getLastRow(); if (last < 2) return null;
  const n = Math.min(last - 1, 400), h = HEADERS[SH.PINGS];
  const rows = sh.getRange(last - n + 1, 1, n, h.length).getValues();
  for (let i = rows.length - 1; i >= 0; i--) { const o = {}; h.forEach((k, j) => o[k] = norm_(rows[i][j])); if (o.lat) return o; }
  return null;
}
function health_() {
  const props = PropertiesService.getScriptProperties();
  const today = today_();
  let errs = [];
  const es = ss_().getSheetByName(SH.ERRORS);
  if (es && es.getLastRow() > 1) { const n = Math.min(es.getLastRow() - 1, 300); errs = es.getRange(es.getLastRow() - n + 1, 1, n, 7).getValues().map(r => ({ t: norm_(r[0]), app: String(r[2]), kind: String(r[3]), msg: String(r[6]) })).filter(e => e.t.slice(0, 10) === today); }
  const bl = props.getProperty('BRIDGE_LAST') || '';
  const stuck = readTable_(SH.ORDERS).filter(o => !o['מספר בפריוריטי'] && ['ממתין', 'בשליחה', 'נכשל', 'ממתין לפתיחת לקוח'].indexOf(o['סטטוס פריוריטי']) > -1);
  const lp = lastPingWithLocation_();
  return {
    errorsToday: errs.length, lastErrors: errs.slice(-3).reverse(),
    bridge: viaBridge_() ? { minutes: bl ? minutesSince_(bl) : null, info: props.getProperty('BRIDGE_INFO') || '' } : null,
    stuck: { count: stuck.length, failed: stuck.filter(o => o['סטטוס פריוריטי'] === 'נכשל').length, oldest: stuck.map(o => o['תאריך'] + ' ' + o['שעה']).sort()[0] || '' },
    priorityOn: isPriorityOn_(),
    ping: lp ? { minutes: minutesSince_(lp['זמן']), battery: lp['סוללה %'] } : null,
    work: inWorkHours_(), siteDown: props.getProperty('SITE_DOWN_SINCE') || '',
    waitingNewCustomer: stuck.filter(o => o['סטטוס פריוריטי'] === 'ממתין לפתיחת לקוח').length,
    // קודי הכניסה עדיין ברירת המחדל מהקוד (חוקה III)
    defaultCodes: String(setting_('קוד סוכן')) === '1234' || String(setting_('קוד בעלים')) === '9999',
    pinLocked: pinLocked_()
  };
}

/** שומר (רץ כל 15 דקות): הגשר שותק, הטלפון של הסוכן לא מדווח מיקום. מייל פעם אחת כשנופל ופעם אחת כשחוזר */
function watchdog() {
  const props = PropertiesService.getScriptProperties();
  let to = String(setting_('ניטור שגיאות - מיילים') || '').trim();
  if (!to) { try { to = Session.getEffectiveUser().getEmail(); } catch (e) {} }
  const mail = (subject, title, html) => { if (to) MailApp.sendEmail({ to: to, subject: subject, name: 'CARGO ניטור', htmlBody: wrapEmail_(title, html) }); };
  // 1. הגשר במשרד
  const bl = props.getProperty('BRIDGE_LAST');
  if (viaBridge_() && bl) {
    const lim = Number(setting_('ניטור - דקות בלי גשר') || 60), m = minutesSince_(bl);
    if (m > lim && !props.getProperty('WD_BRIDGE')) {
      props.setProperty('WD_BRIDGE', now_()); log_('ניטור', 'הגשר שותק ' + m + ' דק\'');
      mail('🔴 הגשר במשרד לא מדווח ' + m + ' דקות', 'הגשר לפריוריטי לא מדווח',
        '<p>הדיווח האחרון מהגשר היה ב-' + esc_(bl) + ' (' + esc_(props.getProperty('BRIDGE_INFO') || '') + ').</p><p><b>מה זה אומר:</b> הזמנות של ' + esc_(setting_('שם הסוכן')) + ' ומהפורטל לא נכנסות לפריוריטי, ולא מתעדכנים מלאי, חובות ולקוחות.</p><p><b>מה לעשות:</b> לבדוק שהמחשב במשרד דולק ומחובר לאינטרנט, ושתוכנת הגשר פתוחה. ההזמנות לא הולכות לאיבוד — ייכנסו כשהגשר יחזור.</p>');
    } else if (m <= lim && props.getProperty('WD_BRIDGE')) {
      const since = props.getProperty('WD_BRIDGE'); props.deleteProperty('WD_BRIDGE'); log_('ניטור', 'הגשר חזר');
      mail('🟢 הגשר במשרד חזר לדווח', 'הגשר חזר', '<p>הגשר מדווח שוב (שתק מ-' + esc_(since) + '). הזמנות שחיכו נשלחות עכשיו לפריוריטי.</p>');
    }
  }
  // 2. מיקום מהטלפון של הסוכן — רק בשעות העבודה
  if (!inWorkHours_()) { props.deleteProperty('WD_PING'); return; }
  const lim2 = Number(setting_('ניטור - דקות בלי מיקום') || 60);
  const lp = lastPingWithLocation_();
  const m2 = lp && String(lp['זמן']).slice(0, 10) === today_() ? minutesSince_(lp['זמן']) : null;
  const hour = Number(Utilities.formatDate(new Date(), TZ, 'H')), minute = Number(Utilities.formatDate(new Date(), TZ, 'm'));
  const silent = m2 === null ? (hour * 60 + minute - 8 * 60) > lim2 : m2 > lim2;
  const agent = setting_('שם הסוכן');
  if (silent && !props.getProperty('WD_PING')) {
    props.setProperty('WD_PING', now_()); log_('ניטור', 'אין מיקום מהטלפון');
    const batt = lp && lp['סוללה %'] !== '' ? ' · סוללה בדיווח האחרון: ' + lp['סוללה %'] + '%' : '';
    mail('📵 הטלפון של ' + agent + ' לא מדווח מיקום', 'אין דיווח מיקום מהטלפון',
      '<p>' + (m2 === null ? 'מתחילת יום העבודה לא התקבל אף דיווח מיקום.' : 'הדיווח האחרון היה ב-' + esc_(lp['זמן']) + ' (לפני ' + m2 + ' דקות)' + batt + '.') + '</p>' +
      '<p><b>סיבות אפשריות:</b> הסוללה נגמרה, האפליקציה נסגרה, המיקום (GPS) כבוי, או שאין קליטה.</p><p><b>מה לעשות:</b> להתקשר ל' + esc_(agent) + ' ולבקש לפתוח את אפליקציית CARGO שטח ולוודא שהמיקום דלוק.</p>');
  } else if (!silent && lp && props.getProperty('WD_PING')) {
    props.deleteProperty('WD_PING'); log_('ניטור', 'המיקום חזר');
    mail('🟢 הטלפון של ' + agent + ' מדווח שוב מיקום', 'המיקום חזר', '<p>התקבל דיווח מיקום ב-' + esc_(lp['זמן']) + '.</p>');
  }
}

/** מריצים פעם אחת מהעורך: מוסיף את השומר (כל 15 דקות) בלי לגעת בשאר הטריגרים */
function installWatchdog() {
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'watchdog')) ScriptApp.newTrigger('watchdog').timeBased().everyMinutes(15).create();
  watchdog();
  Logger.log('השומר פועל ✔ בודק כל 15 דקות את הגשר ואת המיקום מהטלפון');
}

/** בדיקה — מריצים פעם אחת מהעורך כדי לראות שהמייל מגיע */
function testErrorAlert() {
  sentryEvent_({ 'אפליקציה': 'בדיקה', 'הודעה': 'בדיקת חיבור ל-Sentry מהשרת ' + now_(), 'מסך': 'testErrorAlert' }, { name: 'TestError' });
  clientError_({ app: 'בדיקה', kind: 'בדיקת ניטור', msg: 'זו בדיקה — אם קיבלת את המייל הזה, הניטור עובד ✓ ' + now_(), user: 'אושר', screen: 'עורך הסקריפט', online: 'כן' });
  Logger.log('נשלח. בדקו את המייל ואת הלשונית "שגיאות" בגיליון');
}

// ===================== מיילים =====================

/** מייל לבעלים על כל הזמנה חדשה של הסוכן */
function emailOrder_(o, coll, source) {
  const to = ownerEmails_(); if (!to) return;
  const lines = readTable_(SH.LINES).filter(l => l['מזהה הזמנה'] === o['מזהה']);
  const html = (o['סטטוס פריוריטי'] === 'לטיפול המשרד' ? '<p style="background:#fff4c2;padding:10px;border-radius:8px"><b>⚠ להקליד בפריוריטי ידנית:</b> ההזמנה כוללת פריטים מהאתר (מק"ט/צבע/מידה) שעוד אין להם מק"ט מלא בפריוריטי, ולכן לא נשלחה אוטומטית.</p>' : '') + '<p><b>' + esc_(o['שם לקוח']) + '</b> (' + esc_(o['מזהה לקוח']) + ')' + (o['אזור'] ? ' · ' + esc_(o['אזור']) : '') + ' · ' + esc_(o['תאריך']) + ' ' + esc_(o['שעה']) + '</p>' +
    '<table cellpadding="5" style="border-collapse:collapse;width:100%;font-size:14px"><tr style="background:#f2f2f2"><th>מק"ט</th><th>דגם</th><th>מידה</th><th>כמות</th><th>מחיר</th></tr>' +
    lines.map(l => '<tr style="border-bottom:1px solid #eee"><td>' + esc_(l['מקט']) + '</td><td>' + esc_(l['דגם'] || l['תיאור']) + '</td><td>' + esc_(l['מידה']) + '</td><td><b>' + esc_(l['כמות']) + '</b></td><td>' + priceCell_(l) + '</td></tr>').join('') + '</table>' +
    '<p>' + o['יחידות'] + ' יחידות' + (Number(o['סכום משוער']) ? ' · <b>₪' + Number(o['סכום משוער']).toLocaleString() + '</b> לפני מע"מ' : '') + '</p>' +
    (o['הערות'] ? '<p>הערות: ' + esc_(o['הערות']) + '</p>' : '') +
    collectionHtml_(coll) +
    (o['תשלום'] === 'ממתין לתשלום' ? '<p style="color:#c00"><b>💳 לקוח בתשלום מראש — ההזמנה ממתינה לתשלום.</b></p>' : '') +
    '<p style="color:#666;font-size:13px">פריוריטי: ' + esc_(o['סטטוס פריוריטי']) + (o['מספר בפריוריטי'] ? ' (' + esc_(o['מספר בפריוריטי']) + ')' : '') + '</p>';
  MailApp.sendEmail({ to: to, subject: (source === 'פורטל' ? '🛒 הזמנה מהפורטל — ' : '🧾 הזמנה חדשה — ') + o['שם לקוח'] + ' — ' + o['יחידות'] + ' יח\'' + (Number(o['סכום משוער']) ? ' · ₪' + Number(o['סכום משוער']).toLocaleString() : ''),
    htmlBody: wrapEmail_(source === 'פורטל' ? '🛒 הזמנה חדשה מהפורטל' + (o['סטטוס פריוריטי'] === 'בדיקה - לא נשלח' ? ' (בדיקה)' : '') : 'הזמנה חדשה מ' + setting_('שם הסוכן'), html + (o['אסמכתא לקוח'] ? '<p>אסמכתא של הלקוח: ' + esc_(o['אסמכתא לקוח']) + '</p>' : '')), name: 'CARGO שטח' });
}

/** טבלת גבייה למייל */
function collectionHtml_(rows) {
  if (!rows || !rows.length) return '';
  const total = rows.reduce((a, r) => a + Number(r['סכום'] || 0), 0);
  return '<p style="margin-bottom:4px"><b>💰 גבייה: ₪' + Math.round(total).toLocaleString() + '</b></p><table cellpadding="4" style="border-collapse:collapse;font-size:13px">' +
    rows.map(r => '<tr><td>' + esc_(r['אמצעי תשלום']) + '</td><td><b>₪' + Number(r['סכום']).toLocaleString() + '</b></td><td>' + (r['אמצעי תשלום'] === 'תשלום בתאריך' ? esc_(r['תאריך תשלום']) : '') + '</td><td style="color:#666">' + esc_(r['סיווג']) + '</td></tr>').join('') + '</table>';
}

/** מייל לבעלים כשהזמנה לא נכנסה לפריוריטי */
function notifyOrderFailed_(o, error) {
  try {
    const to = ownerEmails_(); if (!to) return;
    const lines = readTable_(SH.LINES).filter(l => l['מזהה הזמנה'] === o['מזהה']);
    const html = '<p><b>הזמנה של ' + esc_(o['שם לקוח']) + '</b> (' + esc_(o['מזהה לקוח']) + ') מ-' + esc_(o['תאריך']) + ' ' + esc_(o['שעה'] || '') + ' לא נקלטה בפריוריטי.</p>' +
      '<p style="color:#c00"><b>הסיבה:</b> ' + esc_(String(error).slice(0, 300)) + '</p>' +
      '<table cellpadding="4" style="border-collapse:collapse;font-size:13px"><tr style="background:#f2f2f2"><th>מק"ט</th><th>דגם</th><th>מידה</th><th>כמות</th><th>מחיר</th></tr>' +
      lines.map(l => '<tr><td>' + esc_(l['מקט']) + '</td><td>' + esc_(l['דגם'] || l['תיאור']) + '</td><td>' + esc_(l['מידה']) + '</td><td><b>' + esc_(l['כמות']) + '</b></td><td>' + priceCell_(l) + '</td></tr>').join('') + '</table>' +
      (o['הערות'] ? '<p>הערות: ' + esc_(o['הערות']) + '</p>' : '') +
      '<p>מה לעשות: לתקן את הבעיה (למשל לפתוח את הלקוח בפריוריטי) וללחוץ "שלח שוב" בלוח המעקב, או להקליד את ההזמנה ידנית בפריוריטי.</p>';
    MailApp.sendEmail({ to: to, subject: '⚠ הזמנה לא נכנסה לפריוריטי — ' + o['שם לקוח'], htmlBody: wrapEmail_('הזמנה לא נכנסה לפריוריטי', html), name: 'CARGO שטח' });
  } catch (e) { log_('מייל', 'התראת כישלון נכשלה: ' + e.message); }
}

/** מחיר בשורה: אם אפי הציע מחיר אחר — מציגים מחירון מחוק ולידו המחיר המוצע */
function priceCell_(l) {
  const list = Number(l['מחיר מחירון'] || 0), offer = Number(l['מחיר מוצע'] || 0), pr = Number(l['מחיר'] || 0);
  if (offer > 0) return (list ? '<s style="color:#999">₪' + list + '</s> ' : '') + '<b style="color:#952f33">₪' + offer + '</b>';
  return pr ? '₪' + pr : '—';
}

function ownerEmails_() {
  return String(setting_('מיילים של הבעלים') || '').split(',').map(s => s.trim()).filter(Boolean).join(',');
}

function emailPlan_(rows, isUpdate, added) {
  const isNew = {}; (added || []).forEach(id => isNew[id] = 1);
  const to = ownerEmails_(); if (!to) return;
  const agent = setting_('שם הסוכן');
  const custs = {};
  readTable_(SH.CUSTOMERS).forEach(c => custs[String(c['מזהה'])] = c);
  const body = rows.map(r => {
    const c = custs[String(r['מזהה לקוח'])] || {};
    return '<tr' + (isNew[String(r['מזהה לקוח'])] ? ' style="background:#fff4d6"' : '') + '><td>' + r['סדר'] + '</td><td>' + esc_(r['שעה מתוכננת']) + '</td><td><b>' + esc_(r['שם לקוח']) + '</b>' + (isNew[String(r['מזהה לקוח'])] ? ' <small style="color:#952f33">🆕 נוסף עכשיו</small>' : '') + '</td><td>' + esc_(c['עיר'] || c['אזור'] || '') + '</td><td>' + esc_(c['סוג עסק'] || '') + '</td><td>' + esc_(r['מטרה']) + '</td></tr>';
  }).join('');
  const html = wrapEmail_((isUpdate ? 'עדכון: ' : '') + 'התוכנית של ' + agent + ' להיום — ' + rows.length + ' עצירות',
    (isUpdate && added && added.length ? '<p>נוספו ' + added.length + ' לקוחות במהלך היום (מסומנים בצהוב).</p>' : '') +
    '<table cellpadding="6" style="border-collapse:collapse;width:100%">' +
    '<tr style="background:#f2f2f2"><th>#</th><th>שעה</th><th>לקוח</th><th>עיר</th><th>סוג</th><th>מטרה</th></tr>' + body + '</table>');
  MailApp.sendEmail({ to: to, subject: (isUpdate ? '🔄 עדכון תוכנית — ' : '🚗 תוכנית היום — ') + agent + ' — ' + today_(), htmlBody: html, name: 'CARGO שטח' });
}

/** סיכום סוף יום — רץ אוטומטית */
function sendDailySummary() {
  const to = ownerEmails_(); if (!to) return;
  const day = today_();
  const agent = setting_('שם הסוכן');
  const plan = readTable_(SH.PLAN).filter(r => r['תאריך'] === day);
  const visits = readTable_(SH.VISITS).filter(r => r['תאריך'] === day);
  const orders = readTable_(SH.ORDERS).filter(r => r['תאריך'] === day);
  const lines = readTable_(SH.LINES).filter(r => r['תאריך'] === day);
  if (!plan.length && !visits.length) return;

  const units = orders.reduce((s, o) => s + Number(o['יחידות'] || 0), 0);
  const sum = orders.reduce((s, o) => s + Number(o['סכום משוער'] || 0), 0);
  const planDone = plan.filter(p => visits.some(v => String(v['מזהה לקוח']) === String(p['מזהה לקוח']))).length;
  const sus = Number(setting_('מרחק חשוד (מטר)') || 300);

  const kpi = (label, val) => '<td style="padding:10px;background:#f6f6f6;text-align:center"><div style="font-size:22px;font-weight:bold">' + val + '</div><div style="font-size:12px;color:#666">' + label + '</div></td>';
  let html = '<table width="100%" cellspacing="6"><tr>' +
    kpi('ביקורים', visits.length) + kpi('הזמנות', orders.length) + kpi('יחידות', units) + kpi('ביצוע תוכנית', planDone + '/' + plan.length) +
    '</tr></table>';
  const pings = readTable_(SH.PINGS).filter(p => p['תאריך'] === day);
  html += '<p>דיווחי מיקום מהטלפון: <b>' + pings.filter(p => p.lat).length + '</b>' + (pings.length ? ' · אחרון ' + pings[pings.length - 1]['שעה'] : ' · לא התקבלו דיווחים') +
    (pings.some(p => !p.lat) ? ' · <span style="color:#c00">' + pings.filter(p => !p.lat).length + ' ללא מיקום</span>' : '') + '</p>';
  if (sum) html += '<p>סכום משוער: <b>₪' + sum.toLocaleString() + '</b></p>';

  // תשלומים בתאריך: באיחור + צפוי להיכנס השבוע
  const pays = openPayments_();
  const week = (() => { const d = new Date(day + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + 7); return d.toISOString().slice(0, 10); })();
  const overdue = pays.filter(p => p.overdue), soon = pays.filter(p => !p.overdue && p.payDate <= week);
  if (overdue.length) html += '<h3 style="color:#c00">⚠ תשלומים שתאריכם עבר (' + overdue.length + ') — ₪' + Math.round(overdue.reduce((a, p) => a + p.amount, 0)).toLocaleString() + '</h3><p>' +
    overdue.map(p => '<b>' + esc_(p.cust) + '</b> ₪' + p.amount.toLocaleString() + ' (' + esc_(p.payDate) + ')').join(' · ') + '</p>';
  if (soon.length) html += '<h3>📅 צפוי להיכנס השבוע — ₪' + Math.round(soon.reduce((a, p) => a + p.amount, 0)).toLocaleString() + '</h3><p>' +
    soon.map(p => esc_(p.cust) + ' ₪' + p.amount.toLocaleString() + ' (' + esc_(p.payDate) + ')').join(' · ') + '</p>';
  const coll = collections_(day, day);
  if (coll.count) {
    html += '<h3>💰 גבייה — ₪' + coll.total.toLocaleString() + ' (' + coll.count + ')</h3><p>' +
      Object.keys(coll.byKind).map(k => esc_(k) + ': <b>₪' + coll.byKind[k].toLocaleString() + '</b>').join(' · ') + '</p>' +
      '<table cellpadding="4" style="border-collapse:collapse;font-size:13px">' + coll.items.map(i => '<tr><td><b>' + esc_(i.cust) + '</b></td><td>₪' + i.total.toLocaleString() + '</td><td>' +
        i.parts.map(p => esc_(p.method) + ' ₪' + p.amount.toLocaleString() + (p.method === 'תשלום בתאריך' ? ' (' + esc_(p.payDate) + ')' : '')).join(', ') + '</td></tr>').join('') + '</table>';
  }
  html += '<h3>ביקורים</h3><table cellpadding="6" style="border-collapse:collapse;width:100%"><tr style="background:#f2f2f2"><th>שעה</th><th>לקוח</th><th>תוצאה</th><th>הערות</th><th>מיקום</th></tr>';
  visits.sort((a, b) => String(a['צק-אין']).localeCompare(String(b['צק-אין']))).forEach(v => {
    const dist = v['מרחק מהלקוח (מ)'];
    const loc = v.lat ? '<a href="https://maps.google.com/?q=' + v.lat + ',' + v.lng + '">מפה</a>' + (dist !== '' && Number(dist) > sus ? ' <span style="color:#c00">⚠ ' + dist + 'מ\'</span>' : '') : '—';
    html += '<tr style="border-bottom:1px solid #eee"><td>' + String(v['צק-אין']).slice(11, 16) + '</td><td><b>' + esc_(v['שם לקוח']) + '</b>' + (v['מתוכנן'] === 'כן' ? '' : ' <small>(לא מתוכנן)</small>') + '</td><td>' +
      (v['תוצאה'] === 'הזמנה' ? '✅ הזמנה' : esc_(v['סטטוס מכירה'] || v['תוצאה']) + (v['סיבה'] ? ' · ' + esc_(v['סיבה']) : '')) + '<br><small>' + esc_(v['סוג פעילות'] || '') + '</small></td><td>' + esc_(v['הערות']) + (v['חזרה בתאריך'] ? '<br><small>המשך: ' + esc_(v['משימת המשך'] || '') + ' · ' + v['חזרה בתאריך'] + '</small>' : '') + '</td><td>' + loc + '</td></tr>';
  });
  html += '</table>';

  const fu = openFollowUps_(readTable_(SH.VISITS), []).filter(f => f.overdue);
  if (fu.length) html += '<p style="color:#c00"><b>מעקבים באיחור (' + fu.length + '):</b> ' + fu.slice(0, 10).map(f => esc_(f.cust) + ' (' + f.date + ')').join(', ') + '</p>';
  const missed = plan.filter(p => !visits.some(v => String(v['מזהה לקוח']) === String(p['מזהה לקוח'])));
  if (missed.length) html += '<p style="color:#c00"><b>לא בוצע מהתוכנית:</b> ' + missed.map(m => esc_(m['שם לקוח'])).join(', ') + '</p>';

  if (orders.length) {
    html += '<h3>הזמנות</h3>';
    orders.forEach(o => {
      const ol = lines.filter(l => l['מזהה הזמנה'] === o['מזהה']);
      html += '<div style="border:1px solid #ddd;border-radius:6px;padding:8px;margin-bottom:8px"><b>' + esc_(o['שם לקוח']) + '</b> — ' + o['יחידות'] + ' יח\' | פריוריטי: ' + esc_(o['סטטוס פריוריטי']) + (o['מספר בפריוריטי'] ? ' (' + o['מספר בפריוריטי'] + ')' : '') +
        '<table cellpadding="3" style="font-size:13px;margin-top:4px">' + ol.map(l => '<tr><td>' + esc_(l['מקט']) + '</td><td>' + esc_(l['דגם'] || l['תיאור']) + '</td><td>' + esc_(l['מידה']) + '</td><td><b>' + l['כמות'] + '</b></td><td>' + priceCell_(l) + '</td></tr>').join('') + '</table>' +
        (o['הערות'] ? '<small>הערה: ' + esc_(o['הערות']) + '</small>' : '') + '</div>';
    });
  }
  MailApp.sendEmail({ to: to, subject: '📊 סיכום יום — ' + agent + ' — ' + day + ' | ' + visits.length + ' ביקורים, ' + orders.length + ' הזמנות', htmlBody: wrapEmail_('סיכום היום של ' + agent, html), name: 'CARGO שטח' });
}

/** אם עד שעה מסוימת לא הוגשה תוכנית — תזכורת לבעלים */
function morningPlanCheck() {
  const day = Number(Utilities.formatDate(new Date(), TZ, 'u')); // לפי שעון ישראל: 1=שני ... 5=שישי, 6=שבת, 7=ראשון
  if (day === 5 || day === 6) return;
  if (readTable_(SH.PLAN).some(r => r['תאריך'] === today_())) return;
  const to = ownerEmails_(); if (!to) return;
  MailApp.sendEmail({ to: to, subject: '⏰ ' + setting_('שם הסוכן') + ' עוד לא הגיש תוכנית יום', htmlBody: wrapEmail_('אין תוכנית עדיין', '<p>עד עכשיו לא הוגשה תוכנית יום באפליקציה.</p>'), name: 'CARGO שטח' });
}

function wrapEmail_(title, inner) {
  return '<div dir="rtl" style="font-family:Arial,sans-serif;max-width:700px;margin:auto">' +
    '<div style="background:#952f33;color:#fff;padding:14px 16px;border-bottom:4px solid #6d6d6d"><span style="font-weight:900;letter-spacing:2px">CARGO</span> · ' + esc_(title) + '</div>' +
    '<div style="padding:12px 4px">' + inner + '</div></div>';
}

// ===================== התקנה =====================

function setup() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone(TZ);
  Object.keys(HEADERS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const h = HEADERS[name];
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#952f33').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, sh.getMaxRows(), h.length).setNumberFormat('@');
  });

  // רשימות נפתחות בגיליון (כמו בקובץ האקסל)
  const dv = (sheetName, header, list) => {
    const sh = ss.getSheetByName(sheetName); const col = HEADERS[sheetName].indexOf(header) + 1;
    if (col < 1) return;
    sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(true).build());
  };
  dv(SH.CUSTOMERS, 'אזור', REGIONS);
  dv(SH.CUSTOMERS, 'סוג לקוח', CUSTOMER_STAGES);
  dv(SH.CUSTOMERS, 'לקוח עסקי', ['כן', 'לא']);
  dv(SH.PORTAL, 'פעיל', ['כן', 'לא']);
  dv(SH.PORTAL, 'בדיקה', ['כן', '']);
  dv(SH.PRODUCTS, 'מבצע', ['כן', '']);
  ensurePortalDemoUser_();
  dv(SH.VISITS, 'סוג פעילות', ACTIVITY_TYPES);
  dv(SH.VISITS, 'סטטוס מכירה', SALE_STATUSES);

  let st = ss.getSheetByName(SH.SETTINGS);
  if (!st) st = ss.insertSheet(SH.SETTINGS, 0);
  st.setRightToLeft(true);
  if (st.getLastRow() >= 2) {
    const have = {}; st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().forEach(r => have[String(r[0]).trim()] = 1);
    const missing = DEFAULT_SETTINGS.filter(d => !have[d[0]]);
    if (missing.length) st.getRange(st.getLastRow() + 1, 1, missing.length, 3).setValues(missing);
  }
  if (st.getLastRow() < 2) {
    st.getRange(1, 1, 1, 3).setValues([['הגדרה', 'ערך', 'הסבר']]).setFontWeight('bold').setBackground('#952f33').setFontColor('#ffffff');
    st.getRange(2, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    st.getRange('B:B').setNumberFormat('@');
    st.setColumnWidth(1, 200); st.setColumnWidth(2, 260); st.setColumnWidth(3, 420);
  }

  // לקוחות ומוצרים לדוגמה — רק אם הלשוניות ריקות
  if (sheet_(SH.CUSTOMERS).getLastRow() < 2) {
    appendRows_(SH.CUSTOMERS, [
      { 'מזהה': 'DEMO1', 'שם': 'לקוח לדוגמה - חנות כלי עבודה', 'סוג עסק': 'חנות', 'סוג לקוח': 'לקוח קיים', 'אזור': 'שפלה', 'עיר': 'ראשון לציון', 'סטטוס': 'קבוע' },
      { 'מזהה': 'DEMO2', 'שם': 'לקוח לדוגמה - מפעל', 'סוג עסק': 'מפעל', 'סוג לקוח': 'לקוח קיים', 'אזור': 'מרכז', 'עיר': 'חולון', 'סטטוס': 'קבוע' }
    ]);
  }
  if (sheet_(SH.PRODUCTS).getLastRow() < 2) {
    appendRows_(SH.PRODUCTS, ['S', 'M', 'L', 'XL', 'XXL'].map(s => ({ 'מקט': 'DEMO-100-' + s, 'דגם': 'מכנס דגמח לדוגמה', 'תיאור': 'מכנס דגמח 6 כיסים', 'מידה': s, 'קטגוריה': 'מכנסיים', 'מחיר': '', 'פעיל': 'כן' })));
  }

  // טריגרים
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  const sumHour = Number(setting_('שעת סיכום יומי') || 18);
  const checkHour = Number(setting_('שעת בדיקת תוכנית') || 9);
  ScriptApp.newTrigger('sendDailySummary').timeBased().everyDays(1).atHour(sumHour).inTimezone(TZ).create();
  ScriptApp.newTrigger('morningPlanCheck').timeBased().everyDays(1).atHour(checkHour).inTimezone(TZ).create();
  ScriptApp.newTrigger('retryPendingOrders').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('nightlyPrioritySync').timeBased().everyDays(1).atHour(2).inTimezone(TZ).create();
  ScriptApp.newTrigger('checkSiteUp').timeBased().everyMinutes(15).create();
  ScriptApp.newTrigger('catalogGapReport').timeBased().everyDays(1).atHour(4).inTimezone(TZ).create();
  ScriptApp.newTrigger('weeklySalesEmail').timeBased().everyDays(1).atHour(9).inTimezone(TZ).create();
  ScriptApp.newTrigger('nightlySiteSync').timeBased().everyDays(1).atHour(3).inTimezone(TZ).create();
  ScriptApp.newTrigger('watchdog').timeBased().everyMinutes(15).create();

  const sh1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('גיליון1');
  if (sh1 && sh1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh1);
  log_('התקנה', 'הושלמה');
  Logger.log('ההתקנה הושלמה ✔ עכשיו: פריסה ← פריסה חדשה ← אפליקציית אינטרנט');
}

// ===================== כלי עזר =====================

/** מריצים פעם אחת מהעורך אחרי עדכון קוד: מוסיף כותרות לעמודות חדשות, בלי לגעת בנתונים ובטריגרים */
function upgradeColumns() {
  const ss = ss_(); let n = 0;
  Object.keys(HEADERS).forEach(name => {
    const sh = ss.getSheetByName(name); if (!sh) return;
    const h = HEADERS[name];
    if (sh.getMaxColumns() < h.length) sh.insertColumnsAfter(sh.getMaxColumns(), h.length - sh.getMaxColumns());
    const cur = sh.getRange(1, 1, 1, h.length).getValues()[0];
    h.forEach((k, i) => { if (String(cur[i]) !== k) { sh.getRange(1, i + 1).setValue(k).setFontWeight('bold').setBackground('#952f33').setFontColor('#ffffff'); n++; } });
  });
  Logger.log('עודכנו ' + n + ' כותרות ✔');
}

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('חסרה לשונית "' + name + '" — הריצו setup');
  return sh;
}

// מטמון קריאה בתוך בקשה אחת — רק בלוח המעקב ובטעינת האפליקציה (קריאה בלבד), כדי לא לקרוא אותה לשונית 10 פעמים
let READ_CACHE_ = null;
function withReadCache_(fn) {
  READ_CACHE_ = {};
  try { return fn(); } finally { READ_CACHE_ = null; }
}
function readTable_(name) {
  if (READ_CACHE_) {
    if (!READ_CACHE_[name]) READ_CACHE_[name] = readTableRaw_(name);
    return READ_CACHE_[name].map(o => Object.assign({}, o));
  }
  return readTableRaw_(name);
}
function readTableRaw_(name) {
  const sh = sheet_(name);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const h = HEADERS[name];
  return sh.getRange(2, 1, last - 1, h.length).getValues().map(r => {
    const o = {};
    h.forEach((k, i) => o[k] = norm_(r[i]));
    return o;
  });
}

function appendRows_(name, objs) {
  if (!objs || !objs.length) return;
  const sh = sheet_(name);
  const h = HEADERS[name];
  const vals = objs.map(o => h.map(k => (o[k] === undefined || o[k] === null) ? '' : String(o[k])));
  const start = sh.getLastRow() + 1;
  const rng = sh.getRange(start, 1, vals.length, h.length);
  rng.setNumberFormat('@');
  rng.setValues(vals);
}

/** כותב את כל הטבלה מחדש בפעולה אחת (מהיר, במקום עדכון תא-תא) */
function writeTable_(name, objs) {
  const sh = sheet_(name);
  const h = HEADERS[name];
  const last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, h.length).clearContent();
  if (!objs.length) return;
  const vals = objs.map(o => h.map(k => (o[k] === undefined || o[k] === null) ? '' : String(o[k])));
  const rng = sh.getRange(2, 1, vals.length, h.length);
  rng.setNumberFormat('@');
  rng.setValues(vals);
}

function updateRow_(name, index0, patch) {
  const sh = sheet_(name);
  const h = HEADERS[name];
  Object.keys(patch).forEach(k => {
    const c = h.indexOf(k);
    if (c > -1) sh.getRange(index0 + 2, c + 1).setNumberFormat('@').setValue(patch[k] === undefined ? '' : String(patch[k]));
  });
}

function deleteRowsWhere_(name, fn) {
  const sh = sheet_(name);
  const rows = readTable_(name);
  for (let i = rows.length - 1; i >= 0; i--) if (fn(rows[i])) sh.deleteRow(i + 2);
}

let SETTINGS_CACHE_ = null;
function setting_(key) {
  if (!SETTINGS_CACHE_) {
    SETTINGS_CACHE_ = {};
    const sh = ss_().getSheetByName(SH.SETTINGS);
    if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(r => SETTINGS_CACHE_[String(r[0]).trim()] = String(r[1]).trim());
    DEFAULT_SETTINGS.forEach(d => { if (SETTINGS_CACHE_[d[0]] === undefined) SETTINGS_CACHE_[d[0]] = d[1]; });
  }
  return SETTINGS_CACHE_[key] === undefined ? '' : SETTINGS_CACHE_[key];
}

function norm_(v) {
  if (v instanceof Date) {
    if (v.getFullYear() < 1901) return Utilities.formatDate(v, TZ, 'HH:mm');
    if (v.getHours() === 0 && v.getMinutes() === 0) return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
    return Utilities.formatDate(v, TZ, 'yyyy-MM-dd HH:mm');
  }
  return v === null || v === undefined ? '' : String(v);
}

function minutesSince_(stamp) {
  const m = String(stamp).match(/(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})/);
  if (!m) return 99999;
  const nowStr = now_().match(/(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})/);
  const toMin = a => Date.UTC(+a[1], +a[2] - 1, +a[3], +a[4], +a[5]) / 60000;
  return Math.round(toMin(nowStr) - toMin(m));
}

function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function time_() { return Utilities.formatDate(new Date(), TZ, 'HH:mm'); }
function fmtDate_(d) { return Utilities.formatDate(d, TZ, 'yyyy-MM-dd'); }
function parseDate_(s) { const p = String(s).split('-'); return new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12); }
function uid_(prefix) { return prefix + Utilities.formatDate(new Date(), TZ, 'yyMMddHHmmss') + Math.floor(Math.random() * 900 + 100); }
function esc_(s) { return String(s === undefined || s === null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function log_(type, details) { try { appendRows_(SH.LOG, [{ 'זמן': now_(), 'סוג': type, 'פרטים': details }]); } catch (e) {} }

function haversine_(lat1, lon1, lat2, lon2) {
  const R = 6371000, toR = x => x * Math.PI / 180;
  const dLat = toR(lat2 - lat1), dLon = toR(lon2 - lon1);
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(toR(lat1)) * Math.cos(toR(lat2)) * Math.sin(dLon / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}
