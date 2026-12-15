# Implementation Plan: CARGO שטח — מצב קיים

**Branch**: `002-app-baseline` | **Date**: 2026-12-15 | **Spec**: [spec.md](spec.md)

## Summary

מתעד את הארכיטקטורה כפי שהיא בנויה היום, כבסיס ל-converge ולפיצ'רים הבאים.

## Technical Context

- **Frontend**: `index.html` (אפליקציית שטח, לוח מעקב, דמו מובנה) ו-`portal.html` (פורטל לקוחות).
  HTML ו-JS טהורים, בלי build. ספריות מקומיות: `vendor/chart.umd.min.js` ו-`vendor/leaflet`.
- **Backend**: Google Apps Script (`server/Code.gs`) עם `doPost`. נקודות הכניסה הן `api` (לפי PIN),
  `portal_` (טוקן חתום) ו-`bridge_` (מפתח גשר).
- **Storage**: Google Sheets, לשונית לכל טבלה (`HEADERS`). קריאה מלאה דרך `readTable_` ונעילה עם
  `LockService`.
- **Android**: `android/` היא WebView ו-`Tracker` (AlarmManager כל 30 דקות, `isWorkTime`). בנייה
  דרך `.github/workflows/build-apk.yml`.
- **Priority**: דרך הגשר. הפעולות הן `bridgeConfig`, `bridgePending`, `bridgeResult`, `bridgeOrders`,
  `bridgeCustomers`, `bridgeParts`, `bridgeStock`, `bridgeCredit` ו-`bridgeDebts`. קיים גם מצב
  "ישיר" כגיבוי.
- **Triggers**: סיכום יומי, בדיקת תוכנית, ניסיון חוזר כל שעה, סנכרון לילי, ניטור אתר כל 15 דקות,
  דוח פערי קטלוג, מייל מבצעים וסנכרון אתר.

## Constitution Check

| עיקרון | מצב |
|--------|-----|
| I פשטות | ✓ RTL, בחירה מרשימות, בחירת מוצרים מהירה |
| II אף הזמנה לא אובדת | ✗ אין תור מקומי לפעולות. רק שגיאות נשמרות בטלפון |
| III אין סודות | ✓ טוקן במאפייני הסקריפט, מפתח גשר. ⚠ קודי ברירת מחדל 1234/9999 בקוד |
| IV ארכיטקטורה | ✓ (מצב "ישיר" קיים כהגדרה, ברירת המחדל היא גשר) |
| V מיקום | ✓ `isWorkTime` |
| VI עיצוב | ⚠ מיילים בעיצוב שחור עם כתום |
| VII הרשאות | ⚠ אין הגבלת ניסיונות ל-PIN בשטח |
| VIII דמו | ✓ לכל הפעולות הנוכחיות |
| IX קוד מינימלי | ✓ |

## Touch-points

`index.html` (`call`, `submitOrder`, `submitNoOrder`, `doCheckIn`, `errQueue`), `portal.html`,
`server/Code.gs` (`api`, `roleForPin_`, `finishVisit_`, `checkIn_`, `bridge_`, `buildPriorityOrder_`,
`wrapEmail_`, `readTable_`), `android/.../Tracker.java` (`post`).
