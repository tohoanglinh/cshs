"""Run from repo root with Python Playwright and Chromium installed."""
import base64
from datetime import date, timedelta
import json
import os
import subprocess
import sys
import re
from pathlib import Path
from playwright.sync_api import sync_playwright


def render(name):
    return re.sub(r"<\?!= include\('([^']+)'\); \?>",
                  lambda m: render(m[1]), Path(name + '.html').read_text())


logo_png = base64.b64decode(re.search(r'data:image/png;base64,([A-Za-z0-9+/=]+)',
                              Path('School_Logo.html').read_text())[1], validate=True)
assert logo_png.startswith(b'\x89PNG\r\n\x1a\n') and len(logo_png) <= 16 * 1024
html = re.sub(r'<script src=.*?</script>', '', render('Index'))
assert "<? var cshsAccountLabel = cshsActiveUserEmail_() || 'Không xác định'; ?>" in html
html = html.replace("<? var cshsAccountLabel = cshsActiveUserEmail_() || 'Không xác định'; ?>", '')
# Only synthetic email values are rendered by the browser test.
test_account = 'qa.current.school.account@example.test'
assert html.count("<?= cshsAccountLabel ?>") == 2
html = html.replace("<?= cshsAccountLabel ?>", test_account)
html = re.sub(r'<\? var years.*?</select>',
              '<option value="2627" data-start="2026-09-01" data-end="2027-08-31" '
              'data-date="2026-10-01">2026 – 2027</option></select>', html, flags=re.S)
html = html.replace('<head>', '''<head><script>
const requests = {};
const requestCounts = {};
function runner(ok, fail) {
  return new Proxy({}, {get:(_,key) => {
    if (key === 'withSuccessHandler') return cb => runner(cb,fail);
    if (key === 'withFailureHandler') return cb => runner(ok,cb);
    return (...args) => { requestCounts[key] = (requestCounts[key] || 0) + 1; requests[key] = {ok,fail,args}; };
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
    browser = pw.chromium.launch(executable_path=os.environ.get("CSHS_TEST_CHROMIUM"))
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
        assert page.locator('#mainPage .google-account-email').inner_text() == test_account
        assert page.locator('#mainPage .google-account').is_visible()
        assert page.locator('.google-account:visible').count() == 1
        sidebar = page.locator('.app-sidebar')
        assert sidebar.is_visible() == (width >= 1100)
        emblem = sidebar.locator('.school-emblem') if width >= 1100 else page.locator('.mobile-emblem')
        assert emblem.is_visible()
        assert emblem.evaluate("el => getComputedStyle(el).backgroundImage.startsWith('url(\"data:image/png;base64,')")
        assert sidebar.locator('.sidebar-link').count() == 6
        expected_order = ['Báo cáo CSHS', 'Trực cổng', 'Nhân sự',
                          'Trông trưa', 'Đề nghị vật tư', 'Đánh giá KPI']
        assert page.locator('.menu-card .card-title').all_text_contents() == expected_order
        assert sidebar.locator('.sidebar-link .card-title').all_text_contents() == expected_order
        assert page.evaluate("getComputedStyle(document.body).color") == 'rgb(25, 46, 37)'
        assert page.evaluate("""[...document.querySelectorAll('input,textarea,select')]
            .every(el => el.type === 'hidden' || el.labels.length || el.ariaLabel)""")
        # The same external shortcut is available in the sidebar on desktop
        # and above Advanced on smaller screens. It never navigates CSHS away.
        links = page.locator('.quick-link')
        assert links.count() == 2
        eco_url = 'https://eco.ngoisaohanoi.edu.vn/core_auth/login/?url=/hr'
        for link in links.all():
            assert link.get_attribute('href') == eco_url
            assert link.get_attribute('target') == '_blank'
            assert set(link.get_attribute('rel').split()) == {'noopener', 'noreferrer'}
        visible_link = (sidebar if width >= 1100 else page.locator('.mobile-quick-links')).locator('.quick-link')
        assert visible_link.is_visible() and visible_link.bounding_box()['height'] >= 44
        assert page.locator('.quick-link:visible').count() == 1
        before = page.url
        # Mock the external destination so no actual ECO session or data is accessed.
        page.context.route(eco_url, lambda route: route.fulfill(body='<h1>QA external link</h1>', content_type='text/html'))
        with page.expect_popup() as popup_info:
            visible_link.click()
        popup = popup_info.value
        popup.wait_for_load_state('domcontentloaded')
        assert popup.url == eco_url and popup.locator('h1').inner_text() == 'QA external link'
        assert page.url == before and page.locator('#mainPage').is_visible()
        popup.close()
        # Session diagnostics are after the primary cards and initially collapsed.
        advanced = page.locator('#sessionAdvanced')
        toggle = advanced.locator('summary')
        summary = advanced.locator('.session-summary')
        assert toggle.is_visible() and toggle.bounding_box()['height'] >= 44
        assert not summary.is_visible()
        assert advanced.evaluate("el => el.previousElementSibling.matches('.mobile-quick-links') && el.previousElementSibling.previousElementSibling.matches('.menu-grid')")
        toggle.press('Space')
        assert summary.is_visible()
        assert summary.bounding_box()['y'] > cards.last.bounding_box()['y']
        assert page.locator('#visitedCount').inner_text() == '0'
        toggle.press('Enter')
        assert not summary.is_visible() and advanced.get_attribute('open') is None
        for i in range(6):
            check()
            card = cards.nth(i)
            card.click()
            assert page.inner_text('#moduleName') == card.text_content().strip()
            assert page.locator('.module-account .google-account-email').inner_text() == test_account
            assert page.locator('.module-account').is_visible()
            assert page.locator('.google-account:visible').count() == 1
            module = card.get_attribute('aria-controls')
            assert sidebar.locator('[aria-current="page"]').get_attribute('aria-controls') == module
            if width >= 1100:
                assert page.locator('#'+module).bounding_box()['x'] >= sidebar.bounding_box()['width']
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
                assert not summary.is_visible()
                assert 'Chưa lưu' in card.inner_text()
                toggle.click()
                assert summary.is_visible() and page.inner_text('#draftCount') == '1'
                toggle.click()
                assert not summary.is_visible()
                card.press('Enter')
                assert page.input_value('#ghichuGioAn') == 'Draft'
                page.click('#btnSubmit')
                assert page.is_disabled('#globalSelectNamHoc')
                assert page.evaluate("document.querySelector('#cshsPage').inert")
                page.evaluate("requests.bcLuuBaoCao.fail('offline')")
                assert page.text_content('#errorCount') == '1'
                assert page.input_value('#ghichuGioAn') == 'Draft'
                page.click('#btnSubmit')
                page.evaluate("requests.bcLuuBaoCao.ok({success:true})")
                assert page.text_content('#draftCount') == page.text_content('#errorCount') == '0'
                assert page.get_attribute('.chip', 'aria-pressed') == 'false'
                assert page.is_enabled('#globalSelectNamHoc')
            if i == 1:
                # Both arrows are reachable at every viewport, with one
                # request for the adjacent week and no horizontal overflow.
                week = page.input_value('#tcTuNgay')
                row = page.locator('#tcTableBody tr').first
                assert row.get_attribute('data-ngay') == week
                previous, following = page.locator('#tcTuanTruoc'), page.locator('#tcTuanSau')
                assert previous.bounding_box()['width'] >= 44 and following.bounding_box()['width'] >= 44
                assert previous.bounding_box()['height'] >= 44 and following.bounding_box()['height'] >= 44
                assert previous.bounding_box()['x'] < page.locator('#tcTuNgay').bounding_box()['x'] < following.bounding_box()['x']
                assert page.locator('.tc-week-selector').evaluate('el => el.scrollWidth <= el.clientWidth')
                next_week = (date.fromisoformat(week) + timedelta(days=7)).isoformat()
                count_before = page.evaluate('requestCounts.tcLayDuLieu')
                following.click()
                assert page.input_value('#tcTuNgay') == next_week
                assert page.evaluate('requests.tcLayDuLieu.args[0]') == next_week
                assert page.evaluate('requestCounts.tcLayDuLieu') == count_before + 1
                assert previous.is_disabled() and following.is_disabled()
                page.evaluate("data => requests.tcLayDuLieu.ok(data)", {'dsgv': calls['tcLayDuLieu']['dsgv'], 'lichTruc': []})
                assert row.get_attribute('data-ngay') == next_week
                previous.click()
                assert page.input_value('#tcTuNgay') == week
                assert page.evaluate('requestCounts.tcLayDuLieu') == count_before + 2
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', calls['tcLayDuLieu'])
                assert row.get_attribute('data-ngay') == week
                # Cancel a switch with a draft: keep the selector, rows and
                # unsaved edit, and do not issue a fetch.
                page.click('#btnSua')
                field = row.locator('.tc-select').first
                original = field.input_value()
                field.fill('QA draft gate')
                count_before = page.evaluate('requestCounts.tcLayDuLieu')
                following.click()
                page.wait_for_function('(week) => document.querySelector("#tcTuNgay").value === week', arg=week)
                assert field.input_value() == 'QA draft gate'
                assert page.evaluate('requestCounts.tcLayDuLieu') == count_before
                page.fill('#tcTuNgay', '2026-10-05')
                page.wait_for_function('(week) => document.querySelector("#tcTuNgay").value === week', arg=week)
                assert row.get_attribute('data-ngay') == week
                assert field.input_value() == 'QA draft gate'
                field.fill(original)
                page.click('#btnHuy')
                assert page.is_disabled('#btnLuu')
                # Confirmed navigation discards only the local draft (never saves it).
                page.click('#btnSua')
                row.locator('.tc-select').first.fill('QA discard gate')
                count_before = page.evaluate('requestCounts.tcLayDuLieu')
                page.evaluate('window.Swal = {fire:()=>Promise.resolve({isConfirmed:true})}')
                following.click()
                page.wait_for_function('count => requestCounts.tcLayDuLieu === count + 1', arg=count_before)
                assert page.evaluate('requestCounts.tcLuuLich || 0') == 0
                page.evaluate('window.Swal = {fire:()=>Promise.resolve({})}')
                page.evaluate("requests.tcLayDuLieu.fail('offline')")
                assert previous.is_enabled() and following.is_enabled()
                previous.click()
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', calls['tcLayDuLieu'])
                assert row.locator('.tc-select').first.input_value() == original
                # Partial school-year weeks, including month/year transitions.
                empty_gate = {'dsgv': calls['tcLayDuLieu']['dsgv'], 'lichTruc': []}
                page.fill('#tcTuNgay', '2026-09-01')
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', empty_gate)
                assert previous.is_disabled() and following.is_enabled()
                following.click()
                assert page.input_value('#tcTuNgay') == '2026-09-07'
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', empty_gate)
                previous.click()
                assert page.input_value('#tcTuNgay') == '2026-09-01'
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', empty_gate)
                assert previous.is_disabled()
                page.fill('#tcTuNgay', '2026-12-28')
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', empty_gate)
                assert page.inner_text('#tcDenNgayText') == '1/1/2027'
                following.click()
                assert page.input_value('#tcTuNgay') == '2027-01-04'
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', empty_gate)
                page.fill('#tcTuNgay', '2027-08-30')
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', empty_gate)
                assert following.is_disabled() and previous.is_enabled()
                assert page.locator('#tcTableBody tr').count() == 2
                # Restore the fixture week for the later cross-module regression.
                page.fill('#tcTuNgay', week)
                page.evaluate('data => requests.tcLayDuLieu.ok(data)', calls['tcLayDuLieu'])
            if i == 2:
                # Input events (paste, touch keyboards and clearing) must filter
                # without requiring a physical key-release event.
                page.fill('#inputSearch', 'no matching QA employee')
                assert 'Chưa có dữ liệu.' in page.inner_text('#tbNhanSuBody')
                # Reload after save/open must preserve the active filter, not show all rows.
                page.evaluate('nsTaiDanhSach()')
                page.evaluate('data => requests.nsLayDanhSach.ok(data)', calls['nsLayDanhSach'])
                assert page.input_value('#inputSearch') == 'no matching QA employee'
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

                day = page.input_value('#ttTuNgay')
                source = [{'ngay': day, 'hoTen': 'QA Alpha', 'boPhan': 'CSHS', 'lop': '1A'}]

                # A failed holiday read is not an empty holiday calendar.
                assert page.is_disabled('#ttBtnLuu')
                page.evaluate("requests.ttLayNgayNghi.fail('offline')")
                assert 'Không thể tải ngày nghỉ' in page.inner_text('#ttGhiChuKhoangNgay')
                assert page.is_disabled('#ttBtnThem')
                assert page.is_disabled('#ttBtnLuu')
                page.evaluate('ttLuu()')
                assert page.evaluate('requestCounts.ttLuuTheoKhoangNgay || 0') == 0
                page.locator('#ttGhiChuKhoangNgay button').click()
                page.evaluate('requests.ttLayNgayNghi.ok([])')
                assert page.is_enabled('#ttBtnLuu')

                # Slow and invalidated range callbacks cannot unlock a new range.
                page.fill('#ttDenNgay', '2026-10-02')
                page.evaluate('window.ttOldRange = requests.ttLayTheoKhoangNgay')
                page.fill('#ttDenNgay', '2026-10-03')
                page.evaluate('data => ttOldRange.ok(data)', source)
                assert 'Đang tải' in page.inner_text('#ttDanhSachNgay')
                assert page.is_disabled('#ttBtnLuu')
                page.evaluate("requests.ttLayTheoKhoangNgay.fail('offline')")
                assert 'Không thể tải' in page.inner_text('#ttDanhSachNgay')
                assert page.is_disabled('#ttBtnThem')
                assert page.is_disabled('#ttBtnLuu')
                page.evaluate('ttLuu()')
                assert page.evaluate('requestCounts.ttLuuTheoKhoangNgay || 0') == 0
                page.locator('#ttGhiChuKhoangNgay button').click()
                page.evaluate('requests.ttLayTheoKhoangNgay.ok([])')
                assert 'Chưa có ai' in page.inner_text('#ttDanhSachNgay')
                assert page.is_enabled('#ttBtnLuu')  # confirmed empty, not failure
                page.fill('#ttDenNgay', '2026-10-04')
                page.evaluate('window.ttInvalidRange = requests.ttLayTheoKhoangNgay')
                page.fill('#ttDenNgay', '2026-09-30')
                page.evaluate('data => ttInvalidRange.ok(data)', source)
                assert 'khoảng ngày hợp lệ' in page.inner_text('#ttDanhSachNgay')
                assert page.is_disabled('#ttBtnLuu')
                page.fill('#ttDenNgay', day)
                page.evaluate('data => requests.ttLayTheoKhoangNgay.ok(data)', source)

                # An occupied class must still accept the new assignment,
                # immediately show the red warning, and allow saving.
                page.evaluate('data => requests.ttLayTheoKhoangNgay.ok(data)', source)
                page.fill('#ttDenNgay', '2026-10-02')
                page.evaluate('data => requests.ttLayTheoKhoangNgay.ok(data)', source)
                page.fill('#ttDenNgay', day)
                page.evaluate('data => requests.ttLayTheoKhoangNgay.ok(data)', source)
                page.fill('#ttThang', '2026-11')
                page.evaluate('requests.ttLayTheoKhoangNgay.ok([])')
                page.fill('#ttThang', '2026-10')
                page.evaluate('data => requests.ttLayTheoKhoangNgay.ok(data)', source)
                assert page.evaluate('requestCounts.ttLayTheoThang || 0') == 0
                assert not page.is_visible('#ttCanhBaoKhoang')
                page.fill('#ttHoTen', 'QA Beta')
                page.fill('#ttLop', ' 1a ')
                page.click('#ttBtnThem')
                warning = page.locator('#ttCanhBaoKhoang')
                assert warning.is_visible()
                assert all(s in warning.inner_text() for s in ['Warning', '1A', 'QA Alpha', 'QA Beta', '2 người'])
                assert page.locator('#ttDanhSachNgay .tt-lop-trung').count() == 2
                assert page.is_enabled('#ttBtnLuu')
                page.fill('#ttLocLop', 'no matching class')
                assert warning.is_visible()  # filters must not hide a conflict
                page.fill('#ttLocLop', '')
                page.click('#ttBtnLuu')
                saved = page.evaluate('requests.ttLuuTheoKhoangNgay.args[3]')
                assert len(saved) == 2 and {r['hoTen'] for r in saved} == {'QA Alpha', 'QA Beta'}
                assert page.evaluate('requests.ttLuuTheoKhoangNgay.args[4]') == source
                page.evaluate("requests.ttLuuTheoKhoangNgay.ok({success:true})")
                # Changing the second assignment to another class clears the warning.
                page.fill('#ttHoTen', 'QA Beta')
                page.fill('#ttLop', '2A')
                page.click('#ttBtnThem')
                assert not warning.is_visible()
                assert page.locator('#ttDanhSachNgay .tt-lop-trung').count() == 0

                # Entry only reads the selected range; lookup is loaded on demand.
                assert page.evaluate('requestCounts.ttLayTheoThang || 0') == 0
                assert page.locator('#tt-tab-nhap #ttDanhSachThang').count() == 0
                assert not page.is_visible('#ttBtnXuatExcel')
                month_data = calls['ttThongKeMau']['duLieu']
                month_list = month_data + [
                    {'ngay': f'2026-10-{d:02}', 'ngayHienThi': f'{d:02}/10/2026',
                     'danhSach': [{'hoTen': 'QA Extra', 'boPhan': 'QA', 'lop': '4A'}]}
                    for d in (6, 7, 8)
                ]
                month_list[-1]['danhSach'].append(
                    {'hoTen': 'Đỗ Thị QA', 'boPhan': 'Y tế', 'lop': '4 A1'})
                lookup = page.locator('.tt-nav-item').nth(1)
                entry = page.locator('.tt-nav-item').nth(0)
                lookup.press('Enter')
                assert page.input_value('#ttTcThang') == '2026-10'
                assert page.evaluate('requestCounts.ttLayTheoThang') == 1
                assert page.get_attribute('#ttDanhSachThang', 'aria-busy') == 'true'
                entry.press('Enter')
                lookup.press('Enter')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 1
                # Typing while loading must not replace the loading state or request data.
                page.fill('#ttTcLocHoTen', 'do thi')
                assert 'Đang tải' in page.inner_text('#ttDanhSachThang')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 1
                page.evaluate('data => requests.ttLayTheoThang.ok(data)', month_list)
                assert page.locator('#ttDanhSachThang .tt-month-day-card').count() == 1
                assert 'Đỗ Thị QA' in page.inner_text('#ttDanhSachThang')
                assert '1/2 người' in page.inner_text('#ttDanhSachThang')
                assert '1 ngày · 1 lượt' in page.inner_text('#ttTcKetQua')
                assert page.is_visible('#ttCanhBaoThang')
                assert page.locator('.tt-lookup-person').count() == 1
                assert page.locator('.tt-lookup-dept').inner_text().endswith('Y tế')
                assert page.locator('.tt-lookup-class').inner_text().endswith('4 A1')
                assert page.locator('.tt-lookup-columns').is_visible() == (width > 650)
                page.fill('#ttTcLocBoPhan', 'Y TE')
                page.fill('#ttTcLocLop', ' 4a1 ')
                assert page.locator('#ttDanhSachThang .tt-month-day-card').count() == 1
                assert 'Y tế' in page.inner_text('#ttDanhSachThang')
                assert 'QA Extra' not in page.inner_text('#ttDanhSachThang')
                entry.press('Enter')
                lookup.press('Enter')
                assert page.input_value('#ttTcLocHoTen') == 'do thi'
                assert page.input_value('#ttTcLocBoPhan') == 'Y TE'
                assert page.evaluate('requestCounts.ttLayTheoThang') == 1
                page.fill('#ttTcLocHoTen', 'QA Extra')
                assert 'Không tìm thấy' in page.inner_text('#ttDanhSachThang')
                assert page.is_visible('#ttCanhBaoThang')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 1
                page.click('#ttTcXoaLoc')
                assert page.is_disabled('#ttTcXoaLoc')
                assert all(page.input_value('#' + id) == '' for id in ('ttTcLocHoTen', 'ttTcLocBoPhan', 'ttTcLocLop'))
                assert page.locator('#ttDanhSachThang .tt-month-day-card').count() == 5
                assert not page.is_visible('#ttTcKetQua')
                check()
                assert page.is_visible('#ttCanhBaoThang')
                assert '1 trường hợp' in page.inner_text('#ttCanhBaoThang')
                assert 'QA Zeta' in page.inner_text('#ttCanhBaoThang')
                page.locator('.tt-month-pagination .tt-page-btn').nth(1).click()
                assert 'Trang 2/2' in page.inner_text('.tt-month-pagination')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 1
                entry.press('Enter')
                lookup.press('Enter')
                assert 'Trang 2/2' in page.inner_text('.tt-month-pagination')
                page.fill('#ttTcLocHoTen', 'QA Beta')
                assert page.locator('#ttDanhSachThang .tt-month-day-card').count() == 2
                assert 'QA Zeta' not in page.inner_text('#ttDanhSachThang')
                page.click('#ttTcXoaLoc')
                assert 'Trang 1/2' in page.inner_text('.tt-month-pagination')
                page.fill('#ttTcThang', '2026-11')
                page.evaluate('window.ttOldLookup = requests.ttLayTheoThang')
                page.fill('#ttTcThang', '2026-12')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 3
                assert page.input_value('#ttThang') == '2026-10'
                page.evaluate('data => ttOldLookup.ok(data)', month_data)
                assert page.get_attribute('#ttDanhSachThang', 'aria-busy') == 'true'
                page.evaluate("requests.ttLayTheoThang.fail('offline')")
                assert 'Không thể tải danh sách' in page.inner_text('#ttDanhSachThang')
                page.fill('#ttTcLocBoPhan', 'CSHS')
                assert 'Không thể tải danh sách' in page.inner_text('#ttDanhSachThang')
                page.click('#ttTcXoaLoc')
                assert 'Không thể tải danh sách' in page.inner_text('#ttDanhSachThang')
                page.click('#ttBtnTaiLaiThang')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 4
                page.evaluate('requests.ttLayTheoThang.ok([])')
                assert 'Chưa có ai' in page.inner_text('#ttDanhSachThang')
                entry.press('Enter')
                lookup.press('Enter')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 4
                page.fill('#ttTcThang', '2026-10')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 4
                assert page.is_visible('#ttCanhBaoThang')
                # Canceling a different day preserves the input draft and tab.
                page.locator('#ttDanhSachThang [data-ngay="2026-10-02"]').click()
                page.wait_for_function("document.querySelector('#ttTuNgay').value === '2026-10-01'")
                assert lookup.get_attribute('aria-pressed') == 'true'
                range_count = page.evaluate('requestCounts.ttLayTheoKhoangNgay')
                page.locator('#ttDanhSachThang [data-ngay="2026-10-01"]').click()
                assert entry.get_attribute('aria-pressed') == 'true'
                assert page.evaluate('requestCounts.ttLayTheoKhoangNgay') == range_count
                assert '2A' in page.inner_text('#ttDanhSachNgay')
                page.click('#ttBtnLuu')
                page.evaluate("requests.ttLuuTheoKhoangNgay.ok({success:true})")
                assert page.evaluate('requestCounts.ttLayTheoThang') == 4
                lookup.press('Enter')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 5
                page.evaluate('data => requests.ttLayTheoThang.ok(data)', month_list)
                page.click('#ttBtnTaiLaiThang')
                assert page.evaluate('requestCounts.ttLayTheoThang') == 6
                page.evaluate('data => requests.ttLayTheoThang.ok(data)', month_list)
                check()
                page.locator('.tt-nav-item').nth(2).press('Enter')
                assert page.is_visible('#ttBtnXuatExcel')
                assert page.is_disabled('#ttBtnXuatExcel')
                page.evaluate('data => requests.ttLayThongKeThang.ok(data)', calls['ttThongKeMau'])
                assert page.is_visible('#ttTkCanhBao')
                assert '1 trường hợp' in page.inner_text('#ttTkCanhBao')
                assert page.locator('#ttTkBang tbody .tt-lop-trung').count() == 2
                assert page.locator('#ttTkBang tbody .tt-tk-c2').all_inner_texts() == [
                    'QA Zeta', 'QA An', 'QA Beta', 'QA C']
                assert page.locator('#ttTkBang tbody .tt-tk-tong').all_inner_texts() == ['3', '2', '2', '1']
                check()
                # The month on the statistics tab, not the input tab, is exported.
                page.evaluate("window.taiFileBase64 = (base64, name) => { window.ttDownloaded = {base64,name}; }")
                page.fill('#ttTkThang', '2026-11')
                assert page.input_value('#ttThang') == '2026-10'
                assert page.is_disabled('#ttBtnXuatExcel')
                page.evaluate('data => requests.ttLayThongKeThang.ok(data)', calls['ttThongKeRong'])
                assert not page.is_visible('#ttTkCanhBao')
                assert page.is_enabled('#ttBtnXuatExcel')
                page.click('#ttBtnXuatExcel')
                assert page.evaluate('requests.ttXuatExcel.args') == ['2026-11','2627']
                assert page.is_disabled('#ttBtnXuatExcel')
                page.evaluate("requests.ttXuatExcel.ok({success:true,base64:'UEs=',fileName:'QA.xlsx'})")
                assert page.evaluate('window.ttDownloaded') == {'base64':'UEs=','name':'QA.xlsx'}
                assert page.is_enabled('#ttBtnXuatExcel')
                page.fill('#ttTkThang','2026-12')
                page.evaluate("requests.ttLayThongKeThang.fail('offline')")
                assert page.is_disabled('#ttBtnXuatExcel')
                assert 'Không thể tải thống kê' in page.inner_text('#ttTkBang')
                # Restore the mock draft before navigation tests.
                page.evaluate("ttDanhSachNgayHienTai = JSON.parse(JSON.stringify(ttDanhSachNgayGoc)); ttRenderDanhSachKhoang()")
            tabs = page.locator(':is(.bottom-nav,.tt-bottom-nav,.dv-bottom-nav,.ns-nav-bar,.kpi-tabs):visible button')
            assert tabs.count() == (0 if i == 1 else 3)
            for tab in tabs.all():
                box = tab.bounding_box()
                assert box['height'] >= 44 and box['y'] + box['height'] <= height
                assert page.evaluate("(el) => parseFloat(getComputedStyle(el).fontSize) >= 16", tab.element_handle())
                if width >= 1100:
                    assert tab.evaluate("el=>getComputedStyle(el.parentElement).position") == 'sticky'
                else:
                    assert tab.evaluate("el=>getComputedStyle(el.parentElement).position") == 'fixed'
                tab.press('Enter')
                assert tab.get_attribute('aria-pressed') == 'true'
                assert tab.evaluate("el => getComputedStyle(el).backgroundColor") == 'rgb(8, 104, 61)'
                assert tab.evaluate("el => getComputedStyle(el).color") == 'rgb(255, 255, 255)'
                check()
            page.click('.back-home')
            assert card.is_visible()
            assert card.evaluate("el => el === document.activeElement")
        assert not summary.is_visible()
        toggle.click()
        assert summary.is_visible() and page.inner_text('#visitedCount') == '6'
        toggle.click()
        assert not summary.is_visible()
        if width >= 1100:
            # Direct desktop links use the same state and preserve an unsaved report.
            report = sidebar.locator('[aria-controls="cshsPage"]')
            gate = sidebar.locator('[aria-controls="trucCongPage"]')
            report.click()
            page.evaluate("requests.layDanhSachLop.ok(['1A'])")
            page.evaluate("data => requests.bcLayDanhMucLoi.ok(data)", calls['bcLayDanhMucLoi'])
            page.locator('.nav-item').first.click()
            page.fill('#ghichuGioAn','QA sidebar draft')
            gate.click()
            assert 'Chưa lưu' in report.inner_text()
            assert sidebar.locator('[aria-current="page"]').get_attribute('aria-controls') == 'trucCongPage'
            report.click()
            assert page.input_value('#ghichuGioAn') == 'QA sidebar draft'
            page.fill('#ghichuGioAn','')
            page.click('.back-home')
            assert sidebar.locator('.sidebar-brand').get_attribute('aria-current') == 'page'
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
        page.evaluate("requests.ttLayTheoKhoangNgay.ok([{ngay:'2026-10-01',hoTen:'QA stale lunch'}])")
        page.evaluate("requests.ttLayNgayNghi.ok([{ngay:'2026-10-01',lyDo:'QA stale holiday'}])")
        assert 'QA stale lunch' not in page.text_content('#ttDanhSachNgay')
        assert 'QA stale holiday' not in page.text_content('#ttDanhSachNghi')
        toggle.click()
        assert summary.is_visible() and page.inner_text('#visitedCount') == '0'
        toggle.click()
        assert not summary.is_visible()
        print(width, height, 'passed')
        page.close()
    # Missing email remains an honest fallback, not a false owner identity.
    page = browser.new_page(viewport=dict(width=320, height=640))
    page.set_content(html.replace(test_account, 'Không xác định'))
    assert page.locator('#mainPage .google-account-email').inner_text() == 'Không xác định'
    assert page.locator('#mainPage .google-account').is_visible()
    assert page.evaluate('document.documentElement.scrollWidth <= innerWidth')
    page.close()
    browser.close()
