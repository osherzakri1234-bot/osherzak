# Implementation Plan: חיבור פריוריטי דרך הגשר

**Branch**: `001-priority-bridge-sync` | **Date**: 2026-12-21 | **Spec**: [spec.md](spec.md)

## Summary

סנכרון דו-כיווני בין האפליקציה לפריוריטי. שרת האפליקציה (Apps Script) לא פונה לפריוריטי ישירות, כי
CloudFront של פריוריטי מחזיר 403 לשרתי גוגל. כל התקשורת עוברת דרך "גשר", שמשתמש בפעולות `bridge*`
הקיימות ב-`server/Code.gs`.

## Technical Context

- **API של פריוריטי**: OData, `https://p.priority-connect.online/odata/Priority/tabbfea4.ini/newjean/`,
  עם Personal Access Token (Basic `token:PAT`).
- **מה נבדק ב-2026-12-21** (משיכה מהדפדפן במחשב של אושר):
  - `CUSTOMERS` (+ `MAX_CREDIT`, `MAX_OBLIGO`, `PAYDES`): עובד.
  - `LOGPART`: עובד.
  - `ORDERS` + `ORDERITEMS_SUBFORM`: עובד.
  - מלאי: `LOGPART` + `PARTBALANCE_SUBFORM(WARHSNAME,TBALANCE)` עובד. המלאי הזמין נספר ממחסן 40.
  - חסום ("לא ניתן להפעיל API למסך זה"): `OBLIGO`, `ACCOUNTS`, `ACCOUNTS_RECEIVABLE`, `PARTBAL`.
  - `CUSTBALANCE_SUBFORM` הוא מלאי שנמצא אצל הלקוח, לא חוב.
- **הגשר**: עד שתוחלט דרך קבועה, הגשר רץ בדפדפן של Claude כשאושר מחובר. הדרכים האפשריות: שרת בתל
  אביב (Cloud Run me-west1, לבדיקה ב-`cloud-bridge-test/`), VPS ישראלי, או מכשיר במשרד.

## Constitution Check

- II (אף הזמנה לא אובדת): הזמנות ממתינות ב"ממתין" עד שהגשר זמין. אחרי 30 דקות ב"בשליחה" ההזמנה מסומנת
  לבדיקה. ✓
- III (אין סודות ב-repo): הטוקן ומפתח הגשר נשמרים רק במאפייני הסקריפט ובגשר. ✓
- IV (ארכיטקטורה): הגשר הוא הדרך היחידה לפריוריטי. ✓

## Open decisions

1. האם הזמנה נכנסת כסופית או כטיוטה לאישור (שאלה 1 של ה-clarify).
2. שם שדה האסמכתא בהזמנה (מאלעד, משעול).
3. פתיחת API למסכי חובות, ומסך קבלות בשביל גבייה (משעול).
4. מאילו מחסנים לספור מלאי. ברירת מחדל: 40.
5. איזו דרך לגשר קבוע.
