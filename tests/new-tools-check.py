#!/usr/bin/env python3
"""sheettool 신규 3종(두 표 비교 · 합치기/시트 분리 · 개인정보 마스킹) 브라우저 검증.

로컬:
  PLAYWRIGHT_BROWSERS_PATH=/workspace/.cache/ms-playwright \
  LD_LIBRARY_PATH=/workspace/.browser-libs/usr/lib/x86_64-linux-gnu \
  python3 tests/new-tools-check.py

라이브:
  SHEET_TOOL_URL=https://sheettool.modudot.com VERIFY_DIR=/workspace/browser \
  LOCAL_MODE=0 python3 tests/new-tools-check.py
"""
import csv
import io
import os
import pathlib
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile

from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parents[1]
BASE = os.environ.get("SHEET_TOOL_URL", "http://127.0.0.1:8779").rstrip("/")
LOCAL = os.environ.get("LOCAL_MODE", "1" if BASE.startswith("http://127.0.0.1") else "0") == "1"
VERIFY = pathlib.Path(os.environ.get("VERIFY_DIR", "/workspace/modudot-verify"))
VERIFY.mkdir(parents=True, exist_ok=True)
TMP = pathlib.Path(tempfile.mkdtemp(prefix="sheettool-new-"))

errors = []
console_errors = []
dialog_messages = []
net_requests = []
checks = 0
_server = None

SERVICE_NAMES = ["생활·금융 계산기", "계약·서류 점검", "오늘 환율", "이미지 편집기", "PDF 생성·편집기", "엑셀·CSV 변환기", "QR 생성기", "SEO·마케팅 도구", "네트워크·보안 도구"]


def check(cond, label):
    global checks
    checks += 1
    if cond:
        print("  ✓", label)
    else:
        errors.append(label)
        print("  ✗", label)


def attach(page, tag, block_external=True):
    page.on("pageerror", lambda exc: console_errors.append(f"[{tag}] pageerror: {exc}"))
    page.on("dialog", lambda d: (dialog_messages.append(f"[{tag}] {d.message}"), d.dismiss()))

    def on_console(msg):
        if msg.type != "error":
            return
        text = msg.text
        if any(k in text for k in ("ERR_FAILED", "ERR_ABORTED", "ERR_BLOCKED_BY_CLIENT")):
            return
        if not LOCAL and any(k in text.lower() for k in ("googlesyndication", "adsbygoogle", "cloudflareinsights", "doubleclick", "google")):
            return
        console_errors.append(f"[{tag}] console.error: {text}")

    page.on("console", on_console)
    if block_external:
        def route_handler(route):
            url = route.request.url
            if url.startswith(BASE) or url.startswith("data:") or url.startswith("blob:"):
                route.continue_()
            else:
                route.abort()
        page.route("**/*", route_handler)


def ensure_server():
    global _server
    if not LOCAL:
        return
    try:
        urllib.request.urlopen(BASE + "/index.html", timeout=1.5).read(10)
        return
    except Exception:
        pass
    port = int(BASE.rsplit(":", 1)[1].split("/")[0])
    _server = subprocess.Popen(
        [sys.executable, "-m", "http.server", str(port), "--bind", "127.0.0.1", "--directory", str(ROOT)],
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
    )
    for _ in range(30):
        time.sleep(0.2)
        try:
            urllib.request.urlopen(BASE + "/index.html", timeout=1).read(10)
            return
        except Exception:
            continue
    raise RuntimeError("로컬 HTTP 서버를 시작하지 못했습니다.")


def parse_csv_bytes(data):
    text = data.decode("utf-8-sig")
    return list(csv.reader(io.StringIO(text)))


def open_xlsx(path):
    wb = load_workbook(str(path))
    ws = wb[wb.sheetnames[0]]
    return wb.sheetnames, [[("" if c.value is None else str(c.value)) for c in row] for row in ws.iter_rows()]


def make_fixtures():
    f = {}
    # diff: A는 UTF-8, B는 EUC-KR + 열 순서 다름
    a = "상품코드,상품명,단가,재고,담당팀\n" + "\n".join([
        "P-2001,무선 마우스,12900,40,가나팀",
        "P-2002,기계식 키보드,59000,15,가나팀",
        "P-2003,USB 허브,24000,28,다라팀",
        "P-2005,모니터 받침대,31000,12,다라팀",
        "P-2006,노트북 거치대,27500,20,가나팀",
    ]) + "\n"
    b = "상품명,상품코드,단가,재고,담당팀\n" + "\n".join([
        "무선 마우스,P-2001,12900,40,가나팀",
        "기계식 키보드,P-2002,62000,15,가나팀",
        "USB 허브,P-2003,24000,25,다라팀",
        "웹캠,P-2004,48000,9,마바팀",
        "노트북 거치대,P-2006,27500,20,가나팀",
    ]) + "\n"
    f["diff_a"] = TMP / "diff-a.csv"; f["diff_a"].write_text(a, encoding="utf-8")
    f["diff_b"] = TMP / "diff-b-euckr.csv"; f["diff_b"].write_bytes(b.encode("cp949"))

    # merge: 1) UTF-8 2) EUC-KR(열 순서 다름) 3) TSV(열 추가)
    m1 = "이름,부서,금액\n홍길동,가나팀,120000\n김가나,다라팀,98000\n"
    m2 = "부서,이름,금액\n다라팀,박다라,150000\n가나팀,홍길동,125000\n"
    m3 = "이름\t금액\t비고\n김가나\t99000\t추가 지급\n홍길동\t130000\t\n"
    f["m1"] = TMP / "merge-1.csv"; f["m1"].write_text(m1, encoding="utf-8")
    f["m2"] = TMP / "merge-2-euckr.csv"; f["m2"].write_bytes(m2.encode("cp949"))
    f["m3"] = TMP / "merge-3.tsv"; f["m3"].write_text(m3, encoding="utf-8")

    # 다중 시트 XLSX
    wb = Workbook()
    ws1 = wb.active; ws1.title = "1월"
    ws1.append(["이름", "금액"]); ws1.append(["홍길동", "120000"]); ws1.append(["김가나", "98000"])
    ws2 = wb.create_sheet("2월"); ws2.append(["이름", "금액"]); ws2.append(["박다라", "150000"])
    ws3 = wb.create_sheet("3월 (확정)"); ws3.append(["이름", "금액"]); ws3.append(["홍길동", "130000"])
    f["multi"] = TMP / "다중시트.xlsx"; wb.save(str(f["multi"]))

    # mask: EUC-KR CSV (허구 더미만)
    mk = "이름,연락처,메일,주민,카드,계좌,비고\n" + "\n".join([
        "홍길동,010-1234-5678,hong.gildong@example.com,990101-1234567,1234-5678-9012-3456,110-123-456789,신규",
        "김가나,010-1234-5678,hong.gildong@example.com,990101-1234567,1234-5678-9012-3456,110-123-456789,",
    ]) + "\n"
    f["mask"] = TMP / "mask-euckr.csv"; f["mask"].write_bytes(mk.encode("cp949"))

    bad = TMP / "notes.txt"; bad.write_text("hello", encoding="utf-8")
    f["bad"] = bad
    f["twentyone"] = []
    for i in range(21):
        p = TMP / ("many-%02d.csv" % i)
        p.write_text("번호,값\n%d,%d\n" % (i + 1, (i + 1) * 10), encoding="utf-8")
        f["twentyone"].append(str(p))
    return f


def download(page, click_selector, out_name, timeout=30000):
    with page.expect_download(timeout=timeout) as info:
        page.click(click_selector)
    d = info.value
    path = TMP / out_name
    d.save_as(str(path))
    return d.suggested_filename, path


def scroll_overflow(page):
    return page.evaluate("() => ({doc: document.documentElement.scrollWidth, body: document.body.scrollWidth, w: innerWidth})")


def header_height(page):
    return page.evaluate("() => Math.round(document.querySelector('.site-header').getBoundingClientRect().height)")


def test_diff(browser, fx):
    print("== A. 두 표 비교·키 병합 (/diff-merge.html) ==")
    ctx = browser.new_context(viewport={"width": 1280, "height": 900}, locale="ko-KR", accept_downloads=True)
    page = ctx.new_page()
    attach(page, "diff")
    reqs = []
    page.on("request", lambda r: reqs.append(r.url))
    page.goto(BASE + "/diff-merge.html", wait_until="load")
    page.wait_for_function("() => document.documentElement.dataset.diffReady === 'true' && window.DiffCore && window.SheetCore && window.XLSX")
    page.wait_for_timeout(150)

    check("두 표 비교" in page.title() and "100% 브라우저 처리" in page.title(), f"diff: title {page.title()[:50]}")
    check("서버 전송 0바이트" in page.locator(".trust-badge").inner_text(), "diff: 히어로 로컬 보안 배지")
    check(page.locator("#modudot-menu-life a").all_text_contents() == SERVICE_NAMES, "diff: 모두닷 서비스 메뉴 3그룹 9개")
    check(page.locator("#site-menu a").evaluate_all("els => els.map(e => e.getAttribute('href'))").count('./diff-merge.html') == 1, "diff: ≡ 시트 메뉴에 두 표 비교 링크")
    check(page.locator("#result-empty").is_visible() and page.locator("#result-area").is_hidden(), "diff: 초기 빈 상태")
    check(page.locator("#download-csv").is_disabled() and page.locator("#download-xlsx").is_disabled(), "diff: 초기 다운로드 비활성")
    check(page.locator("#key-a").is_disabled() and page.locator("#key-b").is_disabled(), "diff: 파일 없을 때 키 선택 비활성")
    slots = page.evaluate("""() => Array.from(document.querySelectorAll('.ad-slot')).map(el => ({slot: el.getAttribute('data-ad-slot'), display: getComputedStyle(el).display, h: Math.round(el.getBoundingClientRect().height), empty: el.children.length === 0 && el.textContent.trim() === ''}))""")
    check(len(slots) == 3 and all(s["empty"] and s["display"] == "none" and s["h"] == 0 for s in slots), f"diff: 광고 슬롯 3개 빈 컨테이너·승인 전 display:none {slots}")
    check(page.locator("#tool .ad-slot").count() == 0, "diff: 도구 영역 안에는 광고 슬롯 없음")

    # A-1. 내장 예시
    page.click("#sample-btn")
    page.wait_for_function("() => Number(document.documentElement.dataset.diffCount || '0') > 0")
    page.wait_for_timeout(100)
    check(page.locator("#result-empty").is_hidden() and page.locator("#result-area").is_visible(), "diff: 예시 → 결과 영역 표시")
    stats = page.evaluate("() => ['stat-added','stat-removed','stat-changed','stat-cells','stat-same'].map(id => document.getElementById(id).textContent)")
    check(stats == ["1", "1", "2", "2", "2"], f"diff: 예시 요약 카드(추가1 삭제1 변경2 셀2 동일2) {stats}")
    check("키 「상품코드」 기준" in page.locator("#result-summary").inner_text(), f"diff: 요약 문장 {page.locator('#result-summary').inner_text()[:50]}")
    check(page.locator("#name-a").inner_text() == "예시-1월-상품목록.csv" and page.locator("#name-b").inner_text() == "예시-2월-상품목록.csv", "diff: 예시 파일 정보 배지")
    check(page.locator("#key-a").input_value() == "0" and page.locator("#key-b").input_value() == "0", "diff: 키 열 자동 추정(상품코드=0)")
    tab_counts = page.evaluate("() => Array.from(document.querySelectorAll('.dm-tab')).map(b => b.getAttribute('data-tab') + ':' + b.querySelector('.dm-tab-count').textContent)")
    check(tab_counts == ["all:6", "changed:2", "added:1", "removed:1", "same:2"], f"diff: 필터 탭 건수 {tab_counts}")
    head = page.locator("#diff-thead th").all_inner_texts()
    check(head == ["상태", "키", "상품명", "단가", "재고", "담당팀"], f"diff: 표 헤더 {head}")
    rows = page.evaluate("() => Array.from(document.querySelectorAll('#diff-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(len(rows) == 6 and rows[0] == ["동일", "P-1001", "무선 마우스", "12900", "40", "가나팀"], f"diff: 표 6행·첫 행 동일 {rows[0]}")
    check(rows[1][0] == "변경" and "59000" in rows[1][3] and "62000" in rows[1][3], f"diff: 변경 행 P-1002 단가 59000→62000 {rows[1][:4]}")
    check(rows[3][0] == "삭제" and rows[3][1] == "P-1005", f"diff: 삭제 행 P-1005 {rows[3][:2]}")
    check(rows[4][0] == "동일" and rows[4][1] == "P-1006" and rows[5][0] == "추가" and rows[5][1] == "P-1004", f"diff: 동일 P-1006·추가 행 P-1004 {rows[4][:2]} {rows[5][:2]}")
    changed_cells = page.evaluate("() => Array.from(document.querySelectorAll('#diff-tbody td.diff-cell.is-changed')).map(td => td.innerText.replace(/\\s+/g,' ').trim())")
    check(len(changed_cells) == 2 and "59000" in changed_cells[0] and "62000" in changed_cells[0] and "→" in changed_cells[0], f"diff: 변경 셀 주황 강조 2개 {changed_cells}")
    old_bg = page.evaluate("() => getComputedStyle(document.querySelector('#diff-tbody td.diff-cell.is-changed')).backgroundColor")
    check(old_bg == "rgb(255, 237, 213)", f"diff: 변경 셀 배경 주황(#ffedd5) {old_bg}")
    ch_items = page.evaluate("() => Array.from(document.querySelectorAll('#changes-list li')).map(li => li.innerText.replace(/\\s+/g,' ').trim())")
    check(len(ch_items) == 2 and "P-1002" in ch_items[0] and "단가" in ch_items[0] and "59000" in ch_items[0] and "62000" in ch_items[0], f"diff: 변경된 셀 목록 {ch_items}")
    check("P-1003" in ch_items[1] and "재고" in ch_items[1] and "28" in ch_items[1] and "25" in ch_items[1], f"diff: 변경 셀 두 번째(재고 28→25) {ch_items[1]}")

    # 필터 탭
    page.click('.dm-tab[data-tab="changed"]'); page.wait_for_timeout(80)
    check(page.locator("#diff-tbody tr").count() == 2 and page.locator('.dm-tab[data-tab="changed"]').get_attribute("aria-selected") == "true", "diff: 변경 탭 → 2행")
    page.click('.dm-tab[data-tab="added"]'); page.wait_for_timeout(80)
    check(page.locator("#diff-tbody tr").count() == 1 and "P-1004" in page.locator("#diff-tbody tr").inner_text(), "diff: 추가 탭 → 1행 P-1004")
    page.click('.dm-tab[data-tab="removed"]'); page.wait_for_timeout(80)
    check(page.locator("#diff-tbody tr").count() == 1 and "P-1005" in page.locator("#diff-tbody tr").inner_text(), "diff: 삭제 탭 → 1행 P-1005")
    page.click('.dm-tab[data-tab="same"]'); page.wait_for_timeout(80)
    check(page.locator("#diff-tbody tr").count() == 2 and "2행" in page.locator("#diff-caption").inner_text(), f"diff: 동일 탭 → 2행·캡션 {page.locator('#diff-caption').inner_text()}")
    page.click('.dm-tab[data-tab="all"]'); page.wait_for_timeout(80)
    check(page.locator("#diff-tbody tr").count() == 6, "diff: 전체 탭 → 6행")

    # A-2. CSV·XLSX 다운로드
    prev_dl = page.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')")
    name, path = download(page, "#download-csv", "diff-sample.csv")
    raw = path.read_bytes()
    check(name == "비교결과.csv", f"diff: CSV 파일명 {name}")
    check(raw.startswith(b"\xef\xbb\xbf"), "diff: CSV UTF-8 BOM")
    rows_csv = parse_csv_bytes(raw)
    check(rows_csv[0] == ["상태", "키", "상품명", "단가", "재고", "담당팀", "변경 내역"], f"diff: CSV 헤더 {rows_csv[0]}")
    check(len(rows_csv) == 7, f"diff: CSV 6행 + 헤더 ({len(rows_csv)}행)")
    by_key = {r[1]: r for r in rows_csv[1:]}
    check(by_key["P-1002"][0] == "변경" and by_key["P-1002"][3] == "62000" and "단가: 59000 → 62000" in by_key["P-1002"][6], f"diff: CSV P-1002 행 {by_key['P-1002']}")
    check(by_key["P-1004"][0] == "추가" and by_key["P-1004"][2] == "웹캠" and by_key["P-1005"][0] == "삭제", "diff: CSV 추가·삭제 행 값")
    check(by_key["P-1001"][0] == "동일" and by_key["P-1003"][6] == "재고: 28 → 25", "diff: CSV 동일 행·재고 변경 내역")

    name_x, path_x = download(page, "#download-xlsx", "diff-sample.xlsx")
    sheets, xrows = open_xlsx(path_x)
    check(name_x == "비교결과.xlsx" and sheets == ["비교 결과"], f"diff: XLSX 파일명·시트 {name_x} {sheets}")
    check(xrows[0] == rows_csv[0] and len(xrows) == 7, "diff: XLSX 헤더·행 수 일치")
    xk = {r[1]: r for r in xrows[1:]}
    check(xk["P-1002"][3] == "62000" and xk["P-1004"][2] == "웹캠", "diff: XLSX 값 일치(텍스트 저장)")
    check(page.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')") == prev_dl + 2, "diff: 다운로드 카운터 2회 증가")
    check("다운로드 완료" in page.locator("#status").inner_text(), f"diff: 상태 문구 {page.locator('#status').inner_text()[:50]}")

    # A-3. 실제 파일 업로드 (A UTF-8 · B EUC-KR · 열 순서 다름)
    page.click("#reset-btn"); page.wait_for_timeout(80)
    check(page.locator("#result-empty").is_visible() and page.locator("#download-csv").is_disabled(), "diff: 초기화 → 빈 상태")
    req_before = len(reqs)
    page.set_input_files("#file-a", str(fx["diff_a"]))
    page.wait_for_function("() => document.documentElement.dataset.diffBusy === 'false' && document.getElementById('name-a').textContent === 'diff-a.csv'")
    page.wait_for_timeout(100)
    check(page.locator("#result-empty").is_visible(), "diff: A만 올렸을 때는 아직 빈 상태")
    page.wait_for_function("() => Number(document.documentElement.dataset.diffCount || '0') > 0")
    page.set_input_files("#file-b", str(fx["diff_b"]))
    page.wait_for_function("() => document.documentElement.dataset.diffBusy === 'false' && document.getElementById('name-b').textContent === 'diff-b-euckr.csv'")
    page.wait_for_function("() => document.getElementById('stat-added').textContent !== '0' && document.getElementById('stat-added').textContent !== ''")
    page.wait_for_timeout(120)
    check(page.locator("#name-a").inner_text() == "diff-a.csv" and page.locator("#name-b").inner_text() == "diff-b-euckr.csv", "diff: 업로드 파일명 배지")
    check("EUC-KR(CP949)" in page.locator("#enc-b").inner_text() and "자동 감지" in page.locator("#enc-b").inner_text(), f"diff: B 파일 EUC-KR 자동 감지 {page.locator('#enc-b').inner_text()}")
    check("데이터 5행 · 5열" in page.locator("#rows-a").inner_text() and "데이터 5행 · 5열" in page.locator("#rows-b").inner_text(), f"diff: 행·열 배지 {page.locator('#rows-a').inner_text()} / {page.locator('#rows-b').inner_text()}")
    check(page.locator("#key-a").input_value() == "0" and page.locator("#key-b").input_value() == "1", f"diff: 열 순서가 달라도 이름으로 키 열 대응(A 0→B 1) {page.locator('#key-a').input_value()}/{page.locator('#key-b').input_value()}")
    stats2 = page.evaluate("() => ['stat-added','stat-removed','stat-changed','stat-cells','stat-same'].map(id => document.getElementById(id).textContent)")
    check(stats2 == ["1", "1", "2", "2", "2"], f"diff: 실제 파일 비교 결과 {stats2}")
    rows2 = page.evaluate("() => Array.from(document.querySelectorAll('#diff-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(any(r[1] == "P-2002" and r[0] == "변경" and "59000" in r[3] and "62000" in r[3] for r in rows2), "diff: 실제 파일 P-2002 단가 변경(헤더 순서 달라도 상품명·단가 열 맞춤)")
    check(any(r[1] == "P-2004" and r[0] == "추가" and "웹캠" in r[2] for r in rows2), "diff: 실제 파일 추가 행 P-2004 웹캠")
    check(len([u for u in reqs[req_before:] if not u.startswith(BASE)]) == 0, "diff: 파일 업로드·비교 중 외부 요청 0건")
    check(len([u for u in reqs[req_before:] if u.startswith(BASE)]) == 0, f"diff: 업로드 후 서버로 나간 요청 0건 {reqs[req_before:]}")

    # 키 열 수동 변경
    prev = page.evaluate("() => Number(document.documentElement.dataset.diffCount || '0')")
    page.select_option("#key-a", "1"); page.wait_for_timeout(120)
    check(page.locator("#key-b").input_value() == "0" and "키 「상품명」 기준" in page.locator("#result-summary").inner_text(), f"diff: 키 열을 상품명으로 바꾸면 B도 이름으로 자동 대응 {page.locator('#key-b').input_value()}")
    page.select_option("#key-a", "0"); page.wait_for_timeout(120)
    check(page.locator("#key-b").input_value() == "1" and "키 「상품코드」 기준" in page.locator("#result-summary").inner_text(), "diff: 키 열 되돌림 → 상품코드/B 1열")

    # 인코딩 수동 → 깨짐, 되돌림
    page.select_option("#encoding-select", "utf-8"); page.wait_for_timeout(150)
    check("직접 선택" in page.locator("#enc-b").inner_text(), f"diff: 인코딩 수동 UTF-8 표시 {page.locator('#enc-b').inner_text()}")
    stats_g = page.evaluate("() => ['stat-changed','stat-same'].map(id => document.getElementById(id).textContent)")
    check(stats_g != ["2", "2"], f"diff: UTF-8 강제 시 한글 깨져 비교 결과 달라짐 {stats_g}")
    page.select_option("#encoding-select", "auto"); page.wait_for_timeout(150)
    stats3 = page.evaluate("() => ['stat-added','stat-removed','stat-changed','stat-cells','stat-same'].map(id => document.getElementById(id).textContent)")
    check(stats3 == ["1", "1", "2", "2", "2"] and "자동 감지" in page.locator("#enc-b").inner_text(), "diff: 자동 감지 복귀 → 결과 복구")

    # 헤더 해제/재설정
    page.uncheck("#opt-header"); page.wait_for_timeout(150)
    check("열 1" in page.locator("#key-a option").first.inner_text() or page.locator("#key-a option").first.inner_text().startswith("열"), f"diff: 헤더 해제 → 열 이름이 '열 N' {page.locator('#key-a option').first.inner_text()}")
    page.check("#opt-header"); page.wait_for_timeout(150)
    check("키 「상품코드」 기준" in page.locator("#result-summary").inner_text(), "diff: 헤더 다시 켜기 → 헤더 이름 복구")

    # 오류 처리
    page.set_input_files("#file-a", str(fx["bad"])); page.wait_for_timeout(200)
    check(page.locator("#file-alert").is_visible() and "지원하지 않는 파일 형식" in page.locator("#file-alert").inner_text(), f"diff: 지원하지 않는 형식 안내 {page.locator('#file-alert').inner_text()[:40]}")
    check(page.locator("#name-a").inner_text() == "diff-a.csv" and page.locator("#stat-changed").inner_text() == "2", "diff: 오류 시 이전 결과 유지")

    page.click("#reset-btn"); page.wait_for_timeout(100)
    check(page.locator("#result-empty").is_visible() and page.locator("#info-a").is_hidden() and page.locator("#download-csv").is_disabled(), "diff: 초기화 → 빈 상태·파일 정보 숨김")
    check(page.locator("#key-a").is_disabled() and page.locator("#encoding-select").input_value() == "auto" and page.locator("#opt-header").is_checked(), "diff: 초기화 → 기본 설정 복귀")

    # A-4. 모바일·스크린샷
    page.click("#sample-btn"); page.wait_for_function("() => Number(document.documentElement.dataset.diffCount || '0') > 0"); page.wait_for_timeout(120)
    ov = scroll_overflow(page)
    check(ov["doc"] <= ov["w"] and ov["body"] <= ov["w"], f"diff: 데스크톱 1280px 가로 넘침 0 {ov}")
    check(header_height(page) <= 61, f"diff: 데스크톱 헤더 1줄 ({header_height(page)}px)")
    page.screenshot(path=str(VERIFY / "sheettool-diff-merge.png"), full_page=True)
    for w, h in [(390, 844), (320, 700)]:
        page.set_viewport_size({"width": w, "height": h}); page.wait_for_timeout(150)
        mov = scroll_overflow(page)
        check(mov["doc"] <= mov["w"] and mov["body"] <= mov["w"], f"diff: 모바일 {w}px 가로 넘침 0 {mov}")
        hh = header_height(page)
        check(hh in (54, 55), f"diff: 모바일 {w}px 헤더 1줄 ({hh}px)")
        if w == 390:
            page.screenshot(path=str(VERIFY / "sheettool-diff-merge-mobile.png"), full_page=True)
    page.set_viewport_size({"width": 1280, "height": 900})
    check((VERIFY / "sheettool-diff-merge.png").stat().st_size > 30000 and (VERIFY / "sheettool-diff-merge-mobile.png").stat().st_size > 20000, "diff: 스크린샷 저장(데스크톱·모바일)")
    ctx.close()


def test_merge_split(browser, fx):
    print("== B. 여러 파일 합치기·시트 분리 (/merge-split.html) ==")
    ctx = browser.new_context(viewport={"width": 1280, "height": 900}, locale="ko-KR", accept_downloads=True)
    page = ctx.new_page()
    attach(page, "ms")
    reqs = []
    page.on("request", lambda r: reqs.append(r.url))
    page.goto(BASE + "/merge-split.html", wait_until="load")
    page.wait_for_function("() => document.documentElement.dataset.mergeReady === 'true' && window.MergeCore && window.SheetCore && window.XLSX")
    page.wait_for_timeout(150)

    check("여러 파일 합치기" in page.title() and "100% 브라우저 처리" in page.title(), f"ms: title {page.title()[:50]}")
    check("서버 전송 0바이트" in page.locator(".trust-badge").inner_text(), "ms: 히어로 로컬 보안 배지")
    check(page.locator("#modudot-menu-life a").all_text_contents() == SERVICE_NAMES, "ms: 모두닷 서비스 메뉴 3그룹 9개")
    check(page.locator("#panel-merge").is_visible() and page.locator("#panel-split").is_hidden(), "ms: 초기 모드 = ① 합치기")
    check(page.locator("#merge-empty").is_visible() and page.locator("#merge-download").is_disabled(), "ms: 초기 빈 상태·다운로드 비활성")
    slots = page.evaluate("""() => Array.from(document.querySelectorAll('.ad-slot')).map(el => ({slot: el.getAttribute('data-ad-slot'), display: getComputedStyle(el).display, h: Math.round(el.getBoundingClientRect().height), empty: el.children.length === 0 && el.textContent.trim() === ''}))""")
    check(len(slots) == 3 and all(s["empty"] and s["display"] == "none" and s["h"] == 0 for s in slots), f"ms: 광고 슬롯 3개 빈 컨테이너·승인 전 숨김 {slots}")

    # B-1. 예시 3파일
    page.click("#merge-sample")
    page.wait_for_function("() => Number(document.documentElement.dataset.mergeRenderCount || '0') > 0")
    page.wait_for_timeout(100)
    check(page.locator("#merge-empty").is_hidden() and page.locator("#merge-result").is_visible(), "ms: 예시 → 결과 영역 표시")
    check(page.locator("#merge-list li").count() == 3, f"ms: 파일 목록 3개 ({page.locator('#merge-list li').count()})")
    mstats = page.evaluate("() => ['stat-files','stat-rows','stat-cols','stat-source-rows'].map(id => document.getElementById(id).textContent)")
    check(mstats == ["3", "6", "4", "6"], f"ms: 예시 요약(파일3 행6 열4 원본6) {mstats}")
    mhead = page.locator("#merge-thead th").all_inner_texts()
    check(mhead == ["이름", "부서", "금액", "비고"], f"ms: 헤더 자동 맞춤(열 순서 다른 3파일 합집합) {mhead}")
    mrows = page.evaluate("() => Array.from(document.querySelectorAll('#merge-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(len(mrows) == 6 and mrows[0] == ["홍길동", "가나팀", "120000", ""], f"ms: 첫 행 {mrows[0]}")
    check(mrows[2] == ["박다라", "다라팀", "150000", ""] and mrows[3] == ["홍길동", "가나팀", "125000", ""], f"ms: 열 순서가 다른 2월 파일 행 매핑 {mrows[2]} / {mrows[3]}")
    check(mrows[4] == ["김가나", "", "99000", "추가 지급"] and mrows[5] == ["홍길동", "", "130000", ""], f"ms: 비고 열이 있는 3월 파일 행 {mrows[4:]}")
    check("헤더를 이름 기준으로 맞춰" in page.locator("#merge-summary").inner_text() and "결과 6행" in page.locator("#merge-summary").inner_text(), f"ms: 요약 문장 {page.locator('#merge-summary').inner_text()[:60]}")

    # 출처 파일명 열 옵션
    page.check("#opt-source"); page.wait_for_timeout(120)
    mhead2 = page.locator("#merge-thead th").all_inner_texts()
    mrows2 = page.evaluate("() => Array.from(document.querySelectorAll('#merge-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(mhead2 == ["출처 파일", "이름", "부서", "금액", "비고"], f"ms: 출처 파일명 열 추가 헤더 {mhead2}")
    check(mrows2[0][0] == "예시-1월-지출.csv" and mrows2[2][0] == "예시-2월-지출.csv" and mrows2[4][0] == "예시-3월-지출.csv" and mrows2[4][1] == "김가나", f"ms: 출처 파일명 값 {mrows2[0][0]} / {mrows2[2][0]} / {mrows2[4][0]}")
    check(page.locator("#stat-cols").inner_text() == "5", "ms: 열 수 5로 증가")
    page.uncheck("#opt-source"); page.wait_for_timeout(120)
    check(page.locator("#merge-thead th").all_inner_texts() == ["이름", "부서", "금액", "비고"], "ms: 출처 열 끄면 원래 헤더")

    # B-2. CSV 다운로드 (예시)
    prev_dl = page.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')")
    name, path = download(page, "#merge-download", "merge-sample.csv")
    raw = path.read_bytes()
    check(name == "병합결과.csv" and raw.startswith(b"\xef\xbb\xbf"), f"ms: CSV 파일명·UTF-8 BOM {name}")
    rows_csv = parse_csv_bytes(raw)
    check(rows_csv[0] == ["이름", "부서", "금액", "비고"] and len(rows_csv) == 7, f"ms: CSV 헤더·7행 {rows_csv[0]}")
    check(rows_csv[5] == ["김가나", "", "99000", "추가 지급"], f"ms: CSV 병합 행 값 {rows_csv[5]}")
    # XLSX
    page.select_option("#merge-format", "xlsx")
    name_x, path_x = download(page, "#merge-download", "merge-sample.xlsx")
    sheets, xrows = open_xlsx(path_x)
    check(name_x == "병합결과.xlsx" and sheets == ["병합 결과"], f"ms: XLSX 파일명·시트 {name_x} {sheets}")
    check(xrows[0] == ["이름", "부서", "금액", "비고"] and len(xrows) == 7 and xrows[0][2] == "금액", "ms: XLSX 헤더·행 수")
    check(xrows[1] == ["홍길동", "가나팀", "120000", ""], f"ms: XLSX 값(텍스트 저장) {xrows[1]}")
    check(page.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')") == prev_dl + 2, "ms: 다운로드 카운터 2회 증가")
    check("다운로드 완료" in page.locator("#merge-status").inner_text(), f"ms: 상태 문구 {page.locator('#merge-status').inner_text()[:50]}")
    page.select_option("#merge-format", "csv")

    # B-3. 실제 파일 3개 업로드 (UTF-8 CSV · EUC-KR CSV 열 순서 다름 · TSV)
    page.click("#merge-reset"); page.wait_for_timeout(80)
    check(page.locator("#merge-empty").is_visible() and page.locator("#merge-list").is_hidden(), "ms: 초기화 → 빈 상태")
    req_before = len(reqs)
    page.set_input_files("#merge-files", [str(fx["m1"]), str(fx["m2"]), str(fx["m3"])])
    page.wait_for_function("() => document.querySelectorAll('#merge-list li').length === 3 && document.documentElement.dataset.mergeBusy === 'false'")
    page.wait_for_timeout(150)
    check(page.locator("#merge-list li").count() == 3, "ms: 실제 파일 3개 목록 표시")
    list_txt = page.locator("#merge-list").inner_text()
    check("EUC-KR(CP949)" in list_txt and "자동 감지" in list_txt and "TSV" in list_txt, f"ms: 파일별 인코딩·형식 배지 {list_txt.replace(chr(10), ' | ')[:120]}")
    mstats3 = page.evaluate("() => ['stat-files','stat-rows','stat-cols','stat-source-rows'].map(id => document.getElementById(id).textContent)")
    check(mstats3 == ["3", "6", "4", "6"], f"ms: 실제 파일 3개 병합 요약 {mstats3}")
    r3 = page.evaluate("() => Array.from(document.querySelectorAll('#merge-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(r3[2] == ["박다라", "다라팀", "150000", ""] and r3[4] == ["김가나", "", "99000", "추가 지급"], f"ms: 실제 파일 행 매핑 {r3[2]} / {r3[4]}")
    check(len([u for u in reqs[req_before:] if not u.startswith(BASE)]) == 0 and len([u for u in reqs[req_before:] if u.startswith(BASE)]) == 0, "ms: 업로드·병합 중 외부·서버 요청 0건")

    # 파일 빼기
    page.locator("#merge-list .ms-remove").first.click(); page.wait_for_timeout(150)
    check(page.locator("#merge-list li").count() == 2 and page.locator("#stat-rows").inner_text() == "4" and page.locator("#stat-files").inner_text() == "2", f"ms: 파일 빼기 → 2개·4행 {page.locator('#stat-rows').inner_text()}")
    page.click("#merge-reset"); page.wait_for_timeout(100)

    # 최대 20개 초과
    page.set_input_files("#merge-files", fx["twentyone"])
    page.wait_for_function("() => document.querySelectorAll('#merge-list li').length === 20 && document.documentElement.dataset.mergeBusy === 'false'")
    page.wait_for_timeout(150)
    check(page.locator("#merge-list li").count() == 20 and page.locator("#merge-alert").is_visible() and "최대 20개" in page.locator("#merge-alert").inner_text(), f"ms: 21개 중 20개만 담고 안내 {page.locator('#merge-alert').inner_text()[:50]}")
    page.click("#merge-reset"); page.wait_for_timeout(100)

    # 오류 파일
    page.set_input_files("#merge-files", str(fx["bad"])); page.wait_for_timeout(250)
    check(page.locator("#merge-alert").is_visible() and "지원하지 않는 파일 형식" in page.locator("#merge-alert").inner_text(), "ms: 지원하지 않는 형식 안내")
    check(page.locator("#merge-list li").count() == 0, "ms: 잘못된 파일은 목록에 담기지 않음")

    # B-4. 모드 ② 시트 분리 — 예시 3시트
    page.click("#mode-split"); page.wait_for_timeout(100)
    check(page.locator("#panel-split").is_visible() and page.locator("#panel-merge").is_hidden() and page.evaluate("() => document.documentElement.dataset.mergeMode") == "split", "ms: 모드 ② 탭 전환")
    check(page.locator("#split-empty").is_visible() and page.locator("#split-download").is_disabled(), "ms: 시트 분리 초기 빈 상태")
    page.click("#split-sample")
    page.wait_for_function("() => Number(document.documentElement.dataset.splitLoadCount || '0') > 0")
    page.wait_for_timeout(100)
    sstats = page.evaluate("() => ['stat-sheet-count','stat-sheet-selected','stat-sheet-rows','stat-sheet-cols'].map(id => document.getElementById(id).textContent)")
    check(sstats == ["3", "3", "8", "3"], f"ms: 예시 3시트 요약(시트3 선택3 행8 열3) {sstats}")
    check(page.locator("#sheet-list li").count() == 3 and page.locator("#sheet-list input[type=checkbox]:checked").count() == 3, "ms: 시트 목록 3개·모두 체크")
    check(page.locator("#split-name").inner_text() == "예시-3시트-매출.xlsx" and "시트 3개" in page.locator("#split-sheets-count").inner_text(), f"ms: 시트 파일 정보 {page.locator('#split-info').inner_text().replace(chr(10),' | ')}")
    cap = page.locator("#split-caption").inner_text()
    check("예시-3시트-매출-1월.csv" in cap and "예시-3시트-매출-3월.csv" in cap, f"ms: ZIP 안 CSV 파일 이름 안내 {cap[:80]}")
    # 3월 체크 해제
    page.locator("#sheet-list input[type=checkbox]").nth(2).uncheck(); page.wait_for_timeout(100)
    check(page.locator("#stat-sheet-selected").inner_text() == "2" and page.locator("#stat-sheet-rows").inner_text() == "6" and "3월" not in page.locator("#split-caption").inner_text(), "ms: 3월 체크 해제 → 2시트·6행")
    name_z, path_z = download(page, "#split-download", "merge-sample.zip")
    check(name_z == "예시-3시트-매출-시트별CSV.zip", f"ms: ZIP 파일명 {name_z}")
    with zipfile.ZipFile(path_z) as zf:
        names = zf.namelist()
        check(names == ["예시-3시트-매출-1월.csv", "예시-3시트-매출-2월.csv"], f"ms: ZIP 항목(선택 시트만) {names}")
        check(zf.testzip() is None, "ms: ZIP CRC 검사 통과")
        first = zf.read("예시-3시트-매출-1월.csv")
        check(first.startswith(b"\xef\xbb\xbf"), "ms: ZIP 속 CSV UTF-8 BOM")
        rr = parse_csv_bytes(first)
        check(rr == [["이름", "부서", "금액"], ["홍길동", "가나팀", "120000"], ["김가나", "다라팀", "98000"]], f"ms: ZIP 속 1월 CSV 내용 {rr}")
        r2 = parse_csv_bytes(zf.read("예시-3시트-매출-2월.csv"))
        check(r2 == [["이름", "부서", "금액"], ["박다라", "다라팀", "150000"], ["홍길동", "가나팀", "125000"]], f"ms: ZIP 속 2월 CSV 내용 {r2}")
    check("다운로드 완료" in page.locator("#split-status").inner_text() and "CSV 2개" in page.locator("#split-status").inner_text(), f"ms: 시트 분리 상태 문구 {page.locator('#split-status').inner_text()[:60]}")

    # 실제 다중 시트 XLSX (시트 이름에 공백·괄호 포함)
    page.click("#split-reset"); page.wait_for_timeout(80)
    prev_split = page.evaluate("() => Number(document.documentElement.dataset.splitLoadCount || '0')")
    page.set_input_files("#split-file", str(fx["multi"]))
    page.wait_for_function("n => Number(document.documentElement.dataset.splitLoadCount || '0') > n && document.documentElement.dataset.splitBusy === 'false'", arg=prev_split)
    page.wait_for_timeout(120)
    check(page.locator("#sheet-list li").count() == 3 and page.locator("#split-name").inner_text() == "다중시트.xlsx", "ms: 실제 XLSX 시트 3개 로드")
    sheet_names = page.locator("#sheet-list .ms-sheet-name").all_inner_texts()
    check(sheet_names == ["1월", "2월", "3월 (확정)"], f"ms: 시트 이름 순서 {sheet_names}")
    cap2 = page.locator("#split-caption").inner_text()
    check("다중시트-3월 (확정).csv" in cap2, f"ms: 시트 이름 그대로 파일 이름에 반영 {cap2[:110]}")
    name_z2, path_z2 = download(page, "#split-download", "multi-sheets.zip")
    check(name_z2 == "다중시트-시트별CSV.zip", f"ms: 실제 ZIP 파일명 {name_z2}")
    with zipfile.ZipFile(path_z2) as zf:
        names2 = zf.namelist()
        check(names2 == ["다중시트-1월.csv", "다중시트-2월.csv", "다중시트-3월 (확정).csv"], f"ms: ZIP 항목 {names2}")
        check(zf.testzip() is None, "ms: 실제 ZIP CRC 검사 통과")
        rr1 = parse_csv_bytes(zf.read("다중시트-1월.csv"))
        rr3 = parse_csv_bytes(zf.read("다중시트-3월 (확정).csv"))
        check(rr1 == [["이름", "금액"], ["홍길동", "120000"], ["김가나", "98000"]], f"ms: 1월 시트 CSV {rr1}")
        check(rr3 == [["이름", "금액"], ["홍길동", "130000"]], f"ms: 3월 (확정) 시트 CSV(한글 파일명) {rr3}")
    check(len([u for u in reqs[req_before:] if not u.startswith(BASE)]) == 0, "ms: 시트 분리·ZIP 생성 중 외부 요청 0건")

    # 시트 분리 모드 오류
    page.click("#split-reset"); page.wait_for_timeout(80)
    page.set_input_files("#split-file", str(fx["m1"])); page.wait_for_timeout(250)
    check(page.locator("#split-alert").is_visible() and "엑셀 통합 문서(.xlsx)" in page.locator("#split-alert").inner_text(), f"ms: CSV를 시트 분리에 올리면 안내 {page.locator('#split-alert').inner_text()[:50]}")

    # B-5. 반응형·스크린샷 (모드 ① 예시로)
    page.click("#mode-merge"); page.wait_for_timeout(80)
    if page.locator("#merge-result").is_hidden():
        page.click("#merge-sample"); page.wait_for_timeout(150)
    ov = scroll_overflow(page)
    check(ov["doc"] <= ov["w"] and ov["body"] <= ov["w"], f"ms: 데스크톱 1280px 가로 넘침 0 {ov}")
    check(header_height(page) <= 61, f"ms: 데스크톱 헤더 1줄 ({header_height(page)}px)")
    page.screenshot(path=str(VERIFY / "sheettool-merge-split.png"), full_page=True)
    for w, h in [(390, 844), (320, 700)]:
        page.set_viewport_size({"width": w, "height": h}); page.wait_for_timeout(150)
        mov = scroll_overflow(page)
        check(mov["doc"] <= mov["w"] and mov["body"] <= mov["w"], f"ms: 모바일 {w}px 가로 넘침 0(합치기) {mov}")
        if w == 390:
            page.screenshot(path=str(VERIFY / "sheettool-merge-split-mobile.png"), full_page=True)
            page.click("#mode-split"); page.wait_for_timeout(150)
            mov2 = scroll_overflow(page)
            check(mov2["doc"] <= mov2["w"] and mov2["body"] <= mov2["w"], f"ms: 모바일 390px 가로 넘침 0(시트 분리) {mov2}")
            page.click("#mode-merge"); page.wait_for_timeout(100)
    page.set_viewport_size({"width": 1280, "height": 900})
    check((VERIFY / "sheettool-merge-split.png").stat().st_size > 30000 and (VERIFY / "sheettool-merge-split-mobile.png").stat().st_size > 20000, "ms: 스크린샷 저장(데스크톱·모바일)")
    ctx.close()


def test_mask(browser, fx):
    print("== C. 개인정보 자동 마스킹 (/mask-sheet.html) ==")
    ctx = browser.new_context(viewport={"width": 1280, "height": 900}, locale="ko-KR", accept_downloads=True)
    page = ctx.new_page()
    attach(page, "mask")
    reqs = []
    page.on("request", lambda r: reqs.append(r.url))
    page.goto(BASE + "/mask-sheet.html", wait_until="load")
    page.wait_for_function("() => document.documentElement.dataset.maskReady === 'true' && window.MaskCore && window.SheetCore && window.XLSX")
    page.wait_for_timeout(150)

    check("개인정보 자동 마스킹" in page.title() and "100% 브라우저 처리" in page.title(), f"mask: title {page.title()[:50]}")
    check("서버 전송 0바이트" in page.locator(".trust-badge").inner_text(), "mask: 히어로 로컬 보안 배지")
    check(page.locator("#modudot-menu-life a").all_text_contents() == SERVICE_NAMES, "mask: 모두닷 서비스 메뉴 3그룹 9개")
    check(page.locator("#site-menu a").evaluate_all("els => els.map(e => e.getAttribute('href'))").count('./mask-sheet.html') == 1, "mask: ≡ 시트 메뉴에 개인정보 마스킹 링크")
    check(page.locator("#result-empty").is_visible() and page.locator("#result-area").is_hidden(), "mask: 초기 빈 상태")
    check(page.locator("#download-csv").is_disabled() and page.locator("#download-xlsx").is_disabled(), "mask: 초기 다운로드 비활성")
    slots = page.evaluate("""() => Array.from(document.querySelectorAll('.ad-slot')).map(el => ({slot: el.getAttribute('data-ad-slot'), display: getComputedStyle(el).display, h: Math.round(el.getBoundingClientRect().height), empty: el.children.length === 0 && el.textContent.trim() === ''}))""")
    check(len(slots) == 3 and all(s["empty"] and s["display"] == "none" and s["h"] == 0 for s in slots), f"mask: 광고 슬롯 3개 빈 컨테이너·승인 전 숨김 {slots}")

    # C-1. 예시
    page.click("#sample-btn")
    page.wait_for_function("() => Number(document.documentElement.dataset.maskCount || '0') > 0")
    page.wait_for_timeout(100)
    check(page.locator("#result-empty").is_hidden() and page.locator("#result-area").is_visible(), "mask: 예시 → 결과 영역 표시")
    kstats = page.evaluate("() => ['stat-cells','stat-cols','stat-rows'].map(id => document.getElementById(id).textContent)")
    check(kstats == ["20", "5", "4"], f"mask: 예시 요약(셀20 열5 행4) {kstats}")
    tbadges = page.evaluate("() => ['type-phone','type-email','type-rrn','type-card','type-account'].map(id => document.getElementById(id).textContent)")
    check(tbadges == ["전화번호 4", "이메일 4", "주민등록번호 4", "카드번호 4", "계좌번호 4"], f"mask: 유형별 건수 배지 {tbadges}")
    check(page.locator("#col-config .mc-col-row").count() == 8, f"mask: 열 설정 8개 열 ({page.locator('#col-config .mc-col-row').count()})")
    cfg = page.evaluate("""() => Array.from(document.querySelectorAll('#col-config .mc-col-row')).map(r => ({label: r.querySelector('.mc-col-label').textContent, badge: r.querySelector('.badge').textContent, type: r.querySelector('.mc-type').value, mode: r.querySelector('.mc-mode').value, modeDis: r.querySelector('.mc-mode').disabled}))""")
    check(cfg[1]["label"] == "휴대폰" and cfg[1]["type"] == "auto" and "전화번호 4/4" in cfg[1]["badge"], f"mask: 휴대폰 열 자동 감지 {cfg[1]}")
    check(all(cfg[i]["type"] == "auto" for i in [1, 2, 3, 4, 5]) and cfg[0]["type"] == "none" and cfg[6]["type"] == "none" and cfg[7]["type"] == "none", f"mask: 5개 열 자동·이름/부서/메모는 마스킹 안 함 {[c['type'] for c in cfg]}")
    check(cfg[0]["modeDis"] is False and cfg[1]["modeDis"] is False, "mask: 모든 열에서 방식(부분/전체) 선택 가능")
    cmp_items = page.evaluate("() => Array.from(document.querySelectorAll('#compare-list li')).map(li => li.innerText.replace(/\\s+/g,' ').trim())")
    check(len(cmp_items) == 20, f"mask: 전/후 비교 목록 20개 ({len(cmp_items)})")
    check("행 2 · 휴대폰" in cmp_items[0] and "010-1234-5678" in cmp_items[0] and "010-****-5678" in cmp_items[0], f"mask: 비교 첫 항목 {cmp_items[0]}")
    joined = " | ".join(cmp_items)
    for expect in ["ho***@example.com", "990101-1******", "1234-****-****-3456", "110-***-**6789"]:
        check(expect in joined, f"mask: 마스킹 결과 예시 '{expect}'")
    head = page.locator("#mask-thead th").all_inner_texts()
    check(head == ["이름", "휴대폰", "이메일", "주민번호", "카드번호", "계좌번호", "부서", "메모"], f"mask: 미리보기 헤더 {head}")
    mrows = page.evaluate("() => Array.from(document.querySelectorAll('#mask-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(len(mrows) == 4 and mrows[0] == ["홍길동", "010-****-5678", "ho***@example.com", "990101-1******", "1234-****-****-3456", "110-***-**6789", "가나팀", "신규 입사"], f"mask: 마스킹 후 첫 행 {mrows[0]}")
    check(page.locator("#mask-tbody td.mask-cell").count() == 20, f"mask: 주황 강조 셀 20개 ({page.locator('#mask-tbody td.mask-cell').count()})")
    mask_bg = page.evaluate("() => getComputedStyle(document.querySelector('#mask-tbody td.mask-cell')).backgroundColor")
    check(mask_bg == "rgb(255, 237, 213)", f"mask: 마스킹 셀 배경 주황(#ffedd5) {mask_bg}")

    # C-2. 수동 지정 — 전체 가리기 / 유형 변경
    page.select_option('#col-config .mc-col-row:nth-child(7) .mc-mode', 'full'); page.wait_for_timeout(120)
    check(page.locator("#stat-cells").inner_text() == "24" and page.locator("#stat-cols").inner_text() == "6", f"mask: 부서 열 전체 가리기 → 셀 24·열 6 ({page.locator('#stat-cells').inner_text()}/{page.locator('#stat-cols').inner_text()})")
    r_full = page.evaluate("() => Array.from(document.querySelectorAll('#mask-tbody tr')).slice(0,1).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(r_full[0][6] == "***", f"mask: 부서 '가나팀' → '***' {r_full[0][6]}")
    page.select_option('#col-config .mc-col-row:nth-child(2) .mc-mode', 'full'); page.wait_for_timeout(120)
    r_full2 = page.evaluate("() => Array.from(document.querySelectorAll('#mask-tbody tr')).slice(0,1).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(r_full2[0][1] == "***-****-****", f"mask: 휴대폰 전체 가리기 → '***-****-****' {r_full2[0][1]}")
    page.select_option('#col-config .mc-col-row:nth-child(2) .mc-mode', 'partial'); page.wait_for_timeout(120)
    page.select_option('#col-config .mc-col-row:nth-child(7) .mc-mode', 'partial'); page.wait_for_timeout(120)
    check(page.locator("#stat-cells").inner_text() == "20" and page.locator("#stat-cols").inner_text() == "5", "mask: 자동·마스킹 안 함으로 되돌림 → 셀 20·열 5")
    # 계좌번호 열을 전화번호로 잘못 지정했을 때 → 계좌 값은 전화 패턴이 아니라 그대로
    page.select_option('#col-config .mc-col-row:nth-child(6) .mc-type', 'phone'); page.wait_for_timeout(120)
    check(page.locator("#stat-cells").inner_text() == "16", f"mask: 계좌 열을 전화번호로 바꾸면 4개 열만 마스킹(셀 16) {page.locator('#stat-cells').inner_text()}")
    page.select_option('#col-config .mc-col-row:nth-child(6) .mc-type', 'auto'); page.wait_for_timeout(120)
    check(page.locator("#stat-cells").inner_text() == "20", "mask: 계좌 열 자동 복귀 → 셀 20")

    # C-3. CSV·XLSX 다운로드 (예시)
    prev_dl = page.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')")
    name, path = download(page, "#download-csv", "mask-sample.csv")
    raw = path.read_bytes()
    check(name == "예시-연락처-명단-masked.csv" and raw.startswith(b"\xef\xbb\xbf"), f"mask: CSV 파일명·BOM {name}")
    rows_csv = parse_csv_bytes(raw)
    check(rows_csv[0] == ["이름", "휴대폰", "이메일", "주민번호", "카드번호", "계좌번호", "부서", "메모"], f"mask: CSV 헤더 {rows_csv[0]}")
    check(len(rows_csv) == 5 and rows_csv[1] == mrows[0], f"mask: CSV 4행·첫 행 값 일치 {rows_csv[1]}")
    name_x, path_x = download(page, "#download-xlsx", "mask-sample.xlsx")
    sheets, xrows = open_xlsx(path_x)
    check(name_x == "예시-연락처-명단-masked.xlsx" and sheets == ["마스킹 결과"], f"mask: XLSX 파일명·시트 {name_x} {sheets}")
    check(xrows[0] == rows_csv[0] and len(xrows) == 5 and xrows[1][1] == "010-****-5678" and xrows[1][2] == "ho***@example.com", f"mask: XLSX 값 일치 {xrows[1][:4]}")
    check(any(r[1] == "010-1234-5678" for r in rows_csv) is False, "mask: 저장 파일에 원본 전화번호 잔존 없음")
    check(page.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')") == prev_dl + 2, "mask: 다운로드 카운터 2회 증가")
    check("다운로드 완료" in page.locator("#status").inner_text(), f"mask: 상태 문구 {page.locator('#status').inner_text()[:50]}")

    # C-4. 실제 EUC-KR CSV 업로드
    page.click("#reset-btn"); page.wait_for_timeout(80)
    check(page.locator("#result-empty").is_visible() and page.locator("#file-info").is_hidden(), "mask: 초기화 → 빈 상태")
    req_before = len(reqs)
    page.set_input_files("#file-input", str(fx["mask"]))
    page.wait_for_function("() => document.documentElement.dataset.maskBusy === 'false' && document.getElementById('file-name').textContent === 'mask-euckr.csv' && Number(document.documentElement.dataset.maskCount || '0') > 0")
    page.wait_for_timeout(120)
    check("EUC-KR(CP949)" in page.locator("#file-encoding").inner_text() and "자동 감지" in page.locator("#file-encoding").inner_text(), f"mask: EUC-KR 자동 감지 {page.locator('#file-encoding').inner_text()}")
    check("데이터 2행 · 7열" in page.locator("#file-rows").inner_text() and page.locator("#file-format").inner_text() == "CSV", f"mask: 파일 배지 {page.locator('#file-info').inner_text().replace(chr(10),' | ')}")
    kstats2 = page.evaluate("() => ['stat-cells','stat-cols','stat-rows'].map(id => document.getElementById(id).textContent)")
    check(kstats2 == ["10", "5", "2"], f"mask: 실제 파일 요약(셀10 열5 행2) {kstats2}")
    cfg2 = page.evaluate("""() => Array.from(document.querySelectorAll('#col-config .mc-col-row')).map(r => ({label: r.querySelector('.mc-col-label').textContent, badge: r.querySelector('.badge').textContent, type: r.querySelector('.mc-type').value}))""")
    check([c["label"] for c in cfg2] == ["이름", "연락처", "메일", "주민", "카드", "계좌", "비고"], f"mask: 열 이름 {[c['label'] for c in cfg2]}")
    check(cfg2[1]["type"] == "auto" and "전화번호" in cfg2[1]["badge"] and cfg2[2]["type"] == "auto" and "이메일" in cfg2[2]["badge"], f"mask: 연락처·메일 자동 감지 {cfg2[1]} / {cfg2[2]}")
    check(cfg2[3]["type"] == "auto" and "주민등록번호" in cfg2[3]["badge"] and cfg2[4]["type"] == "auto" and "카드번호" in cfg2[4]["badge"] and cfg2[5]["type"] == "auto" and "계좌번호" in cfg2[5]["badge"], f"mask: 주민·카드·계좌 자동 감지 {[cfg2[3]['badge'], cfg2[4]['badge'], cfg2[5]['badge']]}")
    check(cfg2[6]["type"] == "none" and cfg2[0]["type"] == "none", "mask: 비고·이름 열은 마스킹 안 함")
    rk = page.evaluate("() => Array.from(document.querySelectorAll('#mask-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(len(rk) == 2 and rk[0] == ["홍길동", "010-****-5678", "ho***@example.com", "990101-1******", "1234-****-****-3456", "110-***-**6789", "신규"], f"mask: 실제 파일 마스킹 행 {rk[0]}")
    check(rk[1] == ["김가나", "010-****-5678", "ho***@example.com", "990101-1******", "1234-****-****-3456", "110-***-**6789", ""], f"mask: 실제 파일 두 번째 행 {rk[1]}")
    check(len([u for u in reqs[req_before:] if not u.startswith(BASE)]) == 0 and len([u for u in reqs[req_before:] if u.startswith(BASE)]) == 0, "mask: 업로드·마스킹 중 외부·서버 요청 0건")
    # 실제 파일 저장
    name2, path2 = download(page, "#download-csv", "mask-euckr-masked.csv")
    rows_csv2 = parse_csv_bytes(path2.read_bytes())
    check(name2 == "mask-euckr-masked.csv" and rows_csv2[1] == rk[0] and len(rows_csv2) == 3, f"mask: 실제 파일 CSV 저장 {name2}")
    # 비고 열 전체 가리기 수동 지정 → 신규 → **
    page.select_option('#col-config .mc-col-row:nth-child(7) .mc-mode', 'full'); page.wait_for_timeout(120)
    rk3 = page.evaluate("() => Array.from(document.querySelectorAll('#mask-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))")
    check(page.locator("#stat-cells").inner_text() == "11" and rk3[0][6] == "**" and rk3[1][6] == "", f"mask: 수동 열 지정 — 비고 '신규' → '**' {rk3[0][6]!r}")
    page.select_option('#col-config .mc-col-row:nth-child(7) .mc-mode', 'partial'); page.wait_for_timeout(120)
    check(page.locator("#stat-cells").inner_text() == "10", "mask: 비고 열 마스킹 안 함 복귀")

    # 인코딩 수동 전환
    page.select_option("#encoding-select", "utf-8"); page.wait_for_timeout(150)
    check("직접 선택" in page.locator("#file-encoding").inner_text(), f"mask: 인코딩 수동 UTF-8 {page.locator('#file-encoding').inner_text()}")
    hdr_g = page.locator("#mask-thead th").all_inner_texts()
    check("연락처" not in hdr_g and any("\ufffd" in h for h in hdr_g), f"mask: UTF-8 강제 → 한글 열 이름 깨짐(대체 문자) {hdr_g[:3]}")
    page.select_option("#encoding-select", "auto"); page.wait_for_timeout(150)
    check("연락처" in page.locator("#mask-thead th").all_inner_texts() and "자동 감지" in page.locator("#file-encoding").inner_text(), "mask: 자동 감지 복귀 → 한글 열 이름 복구")

    # 오류
    page.set_input_files("#file-input", str(fx["bad"])); page.wait_for_timeout(220)
    check(page.locator("#file-alert").is_visible() and "지원하지 않는 파일 형식" in page.locator("#file-alert").inner_text(), "mask: 지원하지 않는 형식 안내")
    check(page.locator("#file-name").inner_text() == "mask-euckr.csv" and page.locator("#stat-cells").inner_text() == "10", "mask: 오류 시 이전 결과 유지")

    # C-5. 반응형·스크린샷
    page.click("#sample-btn"); page.wait_for_function("() => Number(document.documentElement.dataset.maskCount || '0') > 0"); page.wait_for_timeout(120)
    ov = scroll_overflow(page)
    check(ov["doc"] <= ov["w"] and ov["body"] <= ov["w"], f"mask: 데스크톱 1280px 가로 넘침 0 {ov}")
    check(header_height(page) <= 61, f"mask: 데스크톱 헤더 1줄 ({header_height(page)}px)")
    page.screenshot(path=str(VERIFY / "sheettool-mask-sheet.png"), full_page=True)
    for w, h in [(390, 844), (320, 700)]:
        page.set_viewport_size({"width": w, "height": h}); page.wait_for_timeout(150)
        mov = scroll_overflow(page)
        check(mov["doc"] <= mov["w"] and mov["body"] <= mov["w"], f"mask: 모바일 {w}px 가로 넘침 0 {mov}")
        hh = header_height(page)
        check(hh in (54, 55), f"mask: 모바일 {w}px 헤더 1줄 ({hh}px)")
        if w == 390:
            page.screenshot(path=str(VERIFY / "sheettool-mask-sheet-mobile.png"), full_page=True)
    page.set_viewport_size({"width": 1280, "height": 900})
    check((VERIFY / "sheettool-mask-sheet.png").stat().st_size > 30000 and (VERIFY / "sheettool-mask-sheet-mobile.png").stat().st_size > 20000, "mask: 스크린샷 저장(데스크톱·모바일)")
    ctx.close()


def main():
    ensure_server()
    fx = make_fixtures()
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
        test_diff(browser, fx)
        test_merge_split(browser, fx)
        test_mask(browser, fx)
        check(not console_errors, "콘솔/페이지 오류 없음: " + " | ".join(console_errors[:5]))
        check(len(dialog_messages) == 0, "JS 대화상자(alert) 0건: " + " | ".join(dialog_messages[:3]))
        browser.close()

    print(f"\n결과: {checks - len(errors)}/{checks} 통과")
    if errors:
        print("실패 항목:")
        for e in errors:
            print(" -", e)
        sys.exit(1)
    print("임시 파일:", TMP)
    print("검증 스크린샷:", VERIFY)


if __name__ == "__main__":
    try:
        main()
    finally:
        if _server is not None:
            _server.terminate()
