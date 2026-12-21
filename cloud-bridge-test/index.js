// בדיקה חד-פעמית: האם פריוריטי מקבל בקשות משרת של גוגל בתל אביב (me-west1)?
// מחזיר רק קוד תשובה ואת כתובת ה-IP של השרת — בלי נתונים מפריוריטי. למחוק אחרי הבדיקה.
const functions = require('@google-cloud/functions-framework');

functions.http('priorityTest', async (req, res) => {
  const token = process.env.PRIORITY_TOKEN || '';
  const url = 'https://p.priority-connect.online/odata/Priority/tabbfea4.ini/newjean/CUSTOMERS?$top=1&$select=CUSTNAME';
  const out = { region: process.env.FUNCTION_REGION || 'me-west1', hasToken: token.length > 10 };
  try {
    out.ip = (await (await fetch('https://api.ipify.org?format=json')).json()).ip;
  } catch (e) { out.ip = 'לא ידוע'; }
  try {
    const r = await fetch(url, { headers: { Authorization: 'Basic ' + Buffer.from(token + ':PAT').toString('base64'), Accept: 'application/json' } });
    out.status = r.status;
    out.verdict = r.status === 200 ? '✔ פריוריטי מקבל את השרת בתל אביב — אפשר לבנות עליו גשר קבוע'
      : r.status === 403 ? '✘ פריוריטי חוסם גם את השרת בתל אביב (403)'
      : r.status === 401 ? 'השרת עבר את החסימה, אבל הטוקן לא תקין (401)'
      : 'תשובה אחרת: ' + r.status;
  } catch (e) { out.error = String(e); }
  res.set('Content-Type', 'application/json; charset=utf-8').send(JSON.stringify(out, null, 2));
});
