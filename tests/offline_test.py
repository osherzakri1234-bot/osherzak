"""Offline outbox test for index.html with a mocked Apps Script server."""
import json, subprocess, sys, time
from playwright.sync_api import sync_playwright

REPO = sys.argv[1]
srv = subprocess.Popen([sys.executable, '-m', 'http.server', '8765', '-d', REPO],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
time.sleep(1)

today = time.strftime('%Y-%m-%d')
state = {'visits': [], 'orders': [], 'customers': [
    {'מזהה': 'C1', 'שם': 'חנות א', 'עיר': 'חולון'},
    {'מזהה': 'C2', 'שם': 'מפעל ב', 'עיר': 'בת ים'}],
    'calls': [], 'lose_next_finish': False, 'n': 0}


def now():
    return time.strftime('%Y-%m-%d %H:%M')


def api(req):
    a, d = req.get('action'), req.get('data') or {}
    state['calls'].append(a)
    if a == 'login':
        return {'ok': True, 'role': 'agent', 'agent': 'אפי', 'reasons': ['יש מלאי'],
                'lists': {'regions': ['מרכז'], 'stages': ['לקוח קיים'], 'activityTypes': ['ביקור לקוח'],
                          'physicalTypes': ['ביקור לקוח'], 'saleStatuses': ['פתוח', 'לא מעוניין'], 'cashDays': 3}}
    if a == 'bootstrap':
        return {'ok': True, 'data': {'today': today, 'customers': state['customers'], 'products': [
            {'מקט': 'P1-M', 'דגם': 'מכנס', 'תיאור': 'מכנס', 'מידה': 'M', 'מחיר': '50'}],
            'plan': [], 'visits': [v for v in state['visits'] if v['תאריך'] == today],
            'orders': state['orders'], 'followUps': [], 'insights': {}, 'openPayments': [], 'hot': []}}
    if a == 'checkIn':
        state['n'] += 1
        v = {'מזהה': 'V%d' % state['n'], 'תאריך': today, 'מזהה לקוח': d['custId'], 'שם לקוח': d['custName'],
             'סוג פעילות': 'ביקור לקוח', 'צק-אין': now(), 'תוצאה': 'בביקור'}
        state['visits'].append(v)
        return {'ok': True, 'data': v}
    if a == 'finishVisit':
        v = [x for x in state['visits'] if x['מזהה'] == d['visitId']]
        if not v:
            return {'ok': False, 'error': 'הביקור לא נמצא'}
        v[0]['תוצאה'] = 'הזמנה' if d.get('order') else 'ללא הזמנה'
        if d.get('order'):
            state['orders'].append({'מזהה': 'O%d' % len(state['orders']), 'שם לקוח': v[0]['שם לקוח']})
        return {'ok': True, 'data': {'order': None, 'collection': None}}
    if a == 'addCustomer':
        state['customers'].append({'מזהה': d.get('id') or 'NEWX', 'שם': d['name']})
        return {'ok': True, 'data': state['customers'][-1]}
    return {'ok': True, 'data': {}}


def route(r):
    req = json.loads(r.request.post_data or '{}')
    if req.get('action') == 'clientError':
        return r.fulfill(status=200, body='{"ok":true}')
    res = api(req)
    if req.get('action') == 'finishVisit' and state['lose_next_finish']:
        state['lose_next_finish'] = False
        return r.abort()  # server saved it, but the answer is lost
    r.fulfill(status=200, content_type='application/json', body=json.dumps(res, ensure_ascii=False))


fails = []
def check(cond, msg):
    print(('PASS ' if cond else 'FAIL ') + msg)
    if not cond:
        fails.append(msg)

with sync_playwright() as p:
    b = p.chromium.launch(executable_path='/usr/bin/google-chrome', args=['--no-sandbox'])
    ctx = b.new_context()
    ctx.route('https://script.google.com/**', route)
    ctx.route(lambda u: 'sentry' in u or 'ingest' in u, lambda r: r.fulfill(status=200, body='{}'))
    pg = ctx.new_page()
    errors = []
    pg.on('pageerror', lambda e: errors.append(str(e)))
    pg.add_init_script("localStorage.setItem('cargo_pin','1234')")
    pg.goto('http://localhost:8765/index.html')
    pg.wait_for_function("window.S && S.d && S.d.customers", timeout=15000)
    check(state['calls'][:2] == ['login', 'bootstrap'], 'login + bootstrap online')

    # 1. offline check-in + no-order visit
    ctx.set_offline(True)
    pg.evaluate("doCheckIn('C1')")
    pg.wait_for_function("S.activeVisit && /^LV/.test(S.activeVisit['מזהה'])", timeout=8000)
    check(True, 'offline check-in creates local visit')
    pg.evaluate("S.sstatus='לא מעוניין'; S.reason='יש מלאי';")
    pg.evaluate("""(function(){ ['nn','task','fu'].forEach(function(id){ if(!document.getElementById(id)){ var e=document.createElement('input'); e.id=id; document.body.appendChild(e);} }); })()""")
    pg.evaluate("window.readColl = function(){ return null; }; submitNoOrder()")
    pg.wait_for_timeout(800)
    q = pg.evaluate("obGet().map(function(i){return i.action})")
    check(q == ['checkIn', 'finishVisit'], 'queue holds checkIn, finishVisit: %s' % q)
    check(pg.evaluate("document.body.innerText.indexOf('ממתין לשליחה')>-1"), 'pending badge shown')
    check('checkIn' not in state['calls'], 'nothing reached server while offline')

    # 2. reopen with no server reachable: app still opens from phone cache
    ctx.set_offline(False)
    ctx.unroute('https://script.google.com/**')
    ctx.route('https://script.google.com/**', lambda r: r.abort())
    pg.reload()
    pg.wait_for_function("window.S && S.d && S.d.customers", timeout=15000)
    check(pg.evaluate("obGet().length") == 2, 'queue survives reload offline')

    # 3. back online, finishVisit answer is lost once -> must not duplicate
    state['lose_next_finish'] = True
    ctx.unroute('https://script.google.com/**')
    ctx.route('https://script.google.com/**', route)
    pg.evaluate("obFlush()")
    pg.wait_for_timeout(2500)
    pg.evaluate("obFlush()")
    pg.wait_for_timeout(2500)
    check(state['calls'].count('checkIn') == 1, 'checkIn sent exactly once (%d)' % state['calls'].count('checkIn'))
    check(state['calls'].count('finishVisit') == 1, 'finishVisit sent exactly once (%d)' % state['calls'].count('finishVisit'))
    check(pg.evaluate("obGet().length") == 0, 'queue empty after flush')
    check(len(state['visits']) == 1 and state['visits'][0]['תוצאה'] == 'ללא הזמנה', 'server has one closed visit')

    # 4. lost check-in answer: retry must reuse the existing visit
    def lose_checkin(r):
        req = json.loads(r.request.post_data or '{}')
        if req.get('action') == 'checkIn' and not state.get('lost_ci'):
            state['lost_ci'] = True
            api(req)
            return r.abort()
        route(r)
    ctx.unroute('https://script.google.com/**')
    ctx.route('https://script.google.com/**', lose_checkin)
    pg.evaluate("doCheckIn('C2')")
    pg.wait_for_timeout(1500)
    pg.evaluate("obFlush()")
    pg.wait_for_timeout(2500)
    n_c2 = len([v for v in state['visits'] if v['מזהה לקוח'] == 'C2'])
    check(n_c2 == 1, 'lost check-in answer -> one visit on server (%d)' % n_c2)
    check(pg.evaluate("obGet().length") == 0, 'queue empty after dedupe')
    check(not errors, 'no page errors %s' % errors[:3])
    b.close()
srv.terminate()
print('RESULT', 'OK' if not fails else 'FAILED: %d' % len(fails))
