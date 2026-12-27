"""Run from repo root with Python Playwright and Chromium installed."""
import json
import subprocess
import sys
import re
import shutil
from pathlib import Path
from playwright.sync_api import sync_playwright


def render(name):
    return re.sub(r"<\?!= include\('([^']+)'\); \?>",
                  lambda m: render(m[1]), Path(name + '.html').read_text())


html = re.sub(r'<script src=.*?</script>', '', render('Index'))
html = re.sub(r'<\? var years.*?</select>',
              '<option value="2627" data-start="2026-09-01" data-end="2027-08-31" '
              'data-date="2026-10-01">2026 – 2027</option></select>', html, flags=re.S)
html = html.replace('<head>', '''<head><script>
const requests = {};
function runner(ok, fail) {
  return new Proxy({}, {get:(_,key) => {
    if (key === 'withSuccessHandler') return cb => runner(cb,fail);
    if (key === 'withFailureHandler') return cb => runner(ok,cb);
    return (...args) => { requests[key] = {ok,fail,args}; };
  }});
}
const run = runner();
window.Swal = {fire:()=>Promise.resolve({})};
window.google = {script:{run}};
window.exprEval = {Parser:class {}};
</script>''', 1)

fixture = sys.argv[1] if len(sys.argv) > 1 else 'tests/synthetic.json'
calls = json.loads(subprocess.check_output(
    ['node', 'tests/integration.cjs', fixture, '--json', *(['--readback'] if len(sys.argv) > 1 else [])]))['calls']
modules = [
    (['layDanhSachLop', 'bcLayDanhMucLoi'], '#lop', '1A'),
    (['tcLayDuLieu'], '#dsGiaoVien', 'QA Alpha'),
    (['nsLayDanhSach'], '#tbNhanSuBody', 'QA Alpha'),
    (['ttLayDSGV', 'ttLayTheoKhoangNgay'], '#ttDanhSachNgay', 'QA Alpha'),
    (['dvLayTheoThang'], '#dvDanhSachDaLuu', 'QA Paper'),
    (['kpiKhoiTaoDuLieu'], '#kpiNV', 'QA001'),
]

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
        assert page.evaluate("""[...document.querySelectorAll('input,textarea,select')]
            .every(el => el.type === 'hidden' || el.labels.length || el.ariaLabel)""")
        for i in range(6):
            check()
            card = cards.nth(i)
            card.click()
            assert page.inner_text('#moduleName') == card.text_content().strip()
            check()
            assert page.get_attribute('#moduleStatus', 'data-kind') == 'loading'
            if i == 0:
                page.evaluate('requests.layDanhSachLop.ok([])')
                assert page.get_attribute('#moduleStatus', 'data-kind') == 'empty'
                page.click('.back-home')
                card.press('Enter')
            names, selector, expected = modules[i]
            if i == 3:
                # Selecting a name before the roster response should still
                # fill the department when that asynchronous response arrives.
                page.fill('#ttHoTen', calls['ttLayDSGV']['dsgv'][0]['hoTen'])
            for name in names:
                page.evaluate("([key,data]) => requests[key].ok(data)", [name, calls[name]])
            check()
            assert page.get_attribute('#moduleStatus', 'data-kind') == 'success'
            assert expected in page.locator(selector).evaluate(
                'el => el.textContent + Array.from(el.querySelectorAll("option,input"), x => x.value).join()'), i
            if i == 0:
                page.select_option('#lop', '1A')
                page.locator('.chip').press('Space')
                assert page.get_attribute('.chip', 'aria-pressed') == 'true'
                page.fill('#ghichuGioAn', 'Draft')
                page.click('.back-home')
                assert page.inner_text('#draftCount') == '1'
                card.press('Enter')
                assert page.input_value('#ghichuGioAn') == 'Draft'
                page.click('#btnSubmit')
                assert page.is_disabled('#globalSelectNamHoc')
                assert page.evaluate("document.querySelector('#cshsPage').inert")
                page.evaluate("requests.bcLuuBaoCao.fail('offline')")
                assert page.inner_text('#errorCount') == '1'
                assert page.input_value('#ghichuGioAn') == 'Draft'
                page.click('#btnSubmit')
                page.evaluate("requests.bcLuuBaoCao.ok({success:true})")
                assert page.inner_text('#draftCount') == page.inner_text('#errorCount') == '0'
                assert page.get_attribute('.chip', 'aria-pressed') == 'false'
                assert page.is_enabled('#globalSelectNamHoc')
            if i == 1:
                # A dismissed week-change prompt must keep the selected date,
                # rendered week and unsaved edits in sync.
                week = page.input_value('#tcTuNgay')
                row = page.locator('#tcTableBody tr').first
                assert row.get_attribute('data-ngay') == week
                page.click('#btnSua')
                field = row.locator('.tc-select').first
                original = field.input_value()
                field.fill('QA draft gate')
                page.fill('#tcTuNgay', '2026-10-05')
                page.wait_for_function('(week) => document.querySelector("#tcTuNgay").value === week', arg=week)
                assert row.get_attribute('data-ngay') == week
                assert field.input_value() == 'QA draft gate'
                field.fill(original)
                page.click('#btnHuy')
                assert page.is_disabled('#btnLuu')
            if i == 2:
                # Input events (paste, touch keyboards and clearing) must filter
                # without requiring a physical key-release event.
                page.fill('#inputSearch', 'no matching QA employee')
                assert 'Chưa có dữ liệu.' in page.inner_text('#tbNhanSuBody')
                page.fill('#inputSearch', 'QA Alpha')
                assert 'QA Alpha' in page.inner_text('#tbNhanSuBody')
                page.fill('#inputSearch', '')
                assert 'QA Alpha' in page.inner_text('#tbNhanSuBody')
            if i == 3:
                # The roster comes from DsTrongTrua, not DSGV. Name entry
                # accepts typing, paste, whitespace and datalist change events.
                roster = calls['ttLayDSGV']['dsgv']
                person = roster[0]
                assert page.input_value('#ttBoPhan') == person['boPhan']
                page.fill('#ttHoTen', '  ' + person['hoTen'].upper() + '  ')
                assert page.input_value('#ttBoPhan') == person['boPhan']
                page.fill('#ttHoTen', '')
                assert page.input_value('#ttBoPhan') == ''
                page.fill('#ttHoTen', 'QA no matching name')
                assert page.input_value('#ttBoPhan') == ''
                page.evaluate("""name => {
                    const el = document.querySelector('#ttHoTen');
                    el.value = name;
                    el.dispatchEvent(new Event('change', {bubbles:true}));
                }""", person['hoTen'])
                assert page.input_value('#ttBoPhan') == person['boPhan']
                if len(sys.argv) == 1:
                    page.fill('#ttHoTen', 'QA Lunch Only')
                    assert page.input_value('#ttBoPhan') == 'GVBM'
                    page.fill('#ttHoTen', 'QA  Trùng')
                    assert page.input_value('#ttBoPhan') == ''
                    page.fill('#ttHoTen', 'QA Chưa có bộ phận')
                    assert page.input_value('#ttBoPhan') == ''
                    page.fill('#ttHoTen', 'QA Alpha')
                    assert page.input_value('#ttBoPhan') == 'CSHS'
                page.fill('#ttHoTen', '')
                assert page.input_value('#ttBoPhan') == ''
            tabs = page.locator(':is(.bottom-nav,.tt-bottom-nav,.dv-bottom-nav,.ns-nav-bar,.kpi-tabs):visible button')
            assert tabs.count() == (0 if i == 1 else 3)
            for tab in tabs.all():
                box = tab.bounding_box()
                assert box['height'] >= 44 and box['y'] + box['height'] <= height
                tab.press('Enter')
                assert tab.get_attribute('aria-pressed') == 'true'
                check()
            page.click('.back-home')
            assert card.is_visible()
            assert card.evaluate("el => el === document.activeElement")
        assert page.inner_text('#visitedCount') == '6'
        page.evaluate("""window.confirm = () => true;
            const year = document.querySelector('#globalSelectNamHoc');
            const next = year.selectedOptions[0].cloneNode(true);
            next.value = '2728';
            year.add(next);
            year.value = '2728';
            year.dispatchEvent(new Event('change', {bubbles:true}));""")
        check()
        page.evaluate("requests.nsLayDanhSach.ok({headers:['Old'],data:[['Stale']]})")
        assert 'Stale' not in page.text_content('#tbNhanSuBody')
        # The report result contains row indices tied to the previous year.
        page.evaluate("requests.bcLayDanhSach.ok([{rowIndex:2,lop:'QA stale report'}])")
        assert 'QA stale report' not in page.text_content('#listBaoCao')
        assert page.inner_text('#visitedCount') == '0'
        print(width, height, 'passed')
        page.close()
    browser.close()
