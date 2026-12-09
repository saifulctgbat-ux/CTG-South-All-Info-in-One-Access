"""Optional browser smoke test for index.html (needs: pip install playwright && playwright install chromium).

Loads index.html in headless Chromium with the CDN libraries (Chart.js, Firebase) stubbed out, opens every
module tab, and reports JavaScript errors plus the month dropdown contents.  Exit code 1 if any JS error.

    python scripts/smoke_test.py [path/to/index.html]
"""
import sys
from pathlib import Path
from playwright.sync_api import sync_playwright

STUB = """
window.Chart=function(){this.destroy=function(){};this.update=function(){};this.data={datasets:[]}};
window.Chart.register=function(){};window.Chart.getChart=function(){return null};
window.Chart.defaults={font:{},plugins:{legend:{labels:{}},tooltip:{}},scale:{},set:function(){}};
window.firebase={initializeApp:function(){},auth:function(){return{setPersistence:function(){return Promise.resolve()},
onAuthStateChanged:function(cb){cb({email:'test@test'})},signOut:function(){}}}};
window.firebase.auth.Auth={Persistence:{SESSION:'session'}};
"""
VIEWS = ["overview", "directory", "bypartner", "base", "ylp", "kpi", "home", "channel",
         "pricelist", "territories", "partner", "analysis", "tracker"]


def main():
    path = Path(sys.argv[1] if len(sys.argv) > 1 else Path(__file__).resolve().parents[1] / "index.html").resolve()
    errors = []
    with sync_playwright() as p:
        b = p.chromium.launch()
        pg = b.new_page(viewport={"width": 1500, "height": 950})
        cur = ["load"]
        pg.on("pageerror", lambda e: errors.append((cur[0], str(e)[:200])))
        pg.route("**/*", lambda r: r.abort() if r.request.url.startswith("http") else r.continue_())
        pg.add_init_script(STUB)
        pg.goto(f"file://{path}", wait_until="load", timeout=180000)
        pg.wait_for_timeout(5000)
        for v in VIEWS:
            cur[0] = v
            pg.click(f'.nav-btn[data-view="{v}"]')
            pg.wait_for_timeout(1500)
            sels = pg.evaluate("""()=>[...document.querySelectorAll('select')]
                .filter(s=>s.offsetParent!==null&&/month/i.test(s.id))
                .map(s=>s.id+'='+s.value+'  ['+[...s.options].map(o=>o.value).join('|')+']')""")
            print(f"{v:12s}", *sels, sep="\n    " if sels else " ")
        b.close()
    print("\nJS errors:", errors or "none")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
