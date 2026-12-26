"""Run from repo root with Python Playwright and Chromium installed."""
import re
import shutil
from pathlib import Path
from playwright.sync_api import sync_playwright


def render(name):
    return re.sub(r"<\?!= include\('([^']+)'\); \?>",
                  lambda m: render(m[1]), Path(name + '.html').read_text())


html = re.sub(r'<script src=.*?</script>', '', render('Index'))
html = re.sub(r'<\? var years.*?</select>',
              '<option value="2026" data-start="2026-08-01" data-end="2027-07-31" '
              'data-date="2026-10-01">2026 – 2027</option></select>', html, flags=re.S)
html = html.replace('<head>', '''<head><script>
const run = new Proxy({}, {get:()=>()=>run});
window.google = {script:{run}};
window.exprEval = {Parser:class {}};
</script>''', 1)

with sync_playwright() as pw:
    browser = pw.chromium.launch(executable_path=shutil.which('chromium'))
    for width, height in [(1920,1080),(1366,768),(414,896),(393,852),(320,640),(852,393)]:
        page = browser.new_page(viewport=dict(width=width, height=height))
        page.set_default_timeout(2000)
        errors = []
        page.on('pageerror', lambda error: errors.append(str(error)))
        page.set_content(html)

        def check():
            assert not errors, errors
            assert page.evaluate('document.documentElement.scrollWidth <= innerWidth'), (width, i)

        cards = page.locator('.menu-card')
        assert cards.count() == 6
        for i in range(6):
            check()
            card = cards.nth(i)
            card.click()
            assert page.inner_text('#moduleName') == card.text_content().strip()
            check()
            tabs = page.locator(':is(.bottom-nav,.tt-bottom-nav,.dv-bottom-nav,.ns-nav-bar,.kpi-tabs):visible button')
            assert tabs.count() == (0 if i == 1 else 3)
            for tab in tabs.all():
                box = tab.bounding_box()
                assert box['height'] >= 44 and box['y'] + box['height'] <= height
                tab.click()
                check()
            page.click('.back-home')
            assert card.is_visible()
            assert card.evaluate("el => el === document.activeElement")
        print(width, height, 'passed')
        page.close()
    browser.close()
