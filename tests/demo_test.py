import subprocess,sys,time
from playwright.sync_api import sync_playwright
srv=subprocess.Popen([sys.executable,'-m','http.server','8766','-d',sys.argv[1]],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL); time.sleep(1)
with sync_playwright() as p:
    b=p.chromium.launch(executable_path='/usr/bin/google-chrome',args=['--no-sandbox']); pg=b.new_page(); errs=[]
    pg.on('pageerror',lambda e: errs.append(str(e)))
    pg.route(lambda u: not u.startswith('http://localhost'), lambda r: r.abort())
    pg.goto('http://localhost:8766/index.html?demo=1'); pg.wait_for_timeout(1500)
    pg.evaluate("S.pin='1234'; fieldLogin()"); pg.wait_for_timeout(1500)
    c=pg.evaluate("S.d.customers[0]['מזהה']")
    pg.evaluate("doCheckIn('%s')"%c); pg.wait_for_timeout(1500)
    print('active', pg.evaluate("!!S.activeVisit"), 'queue', pg.evaluate("obGet().length"), 'home?', pg.evaluate("S.screen"))
    print('errors', errs[:3]); b.close()
srv.terminate()
