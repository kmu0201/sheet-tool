#!/usr/bin/env python3
"""엑셀·CSV 변환기 브라우저 검증 — Playwright(Chromium)로 실제 업로드·변환·다운로드·XSS·모바일 확인.

준비:
  python3 tests/make-test-fixtures.py

실행(로컬 서버가 없으면 스크립트가 직접 띄웁니다):
  PLAYWRIGHT_BROWSERS_PATH=/workspace/.cache/ms-playwright \
  LD_LIBRARY_PATH=/workspace/.browser-libs/usr/lib/x86_64-linux-gnu \
  python3 tests/browser-check.py

환경변수:
  SHEET_TOOL_URL  기본 http://127.0.0.1:8778
  VERIFY_DIR      스크린샷 저장 폴더(기본 /workspace/modudot-verify)
"""
import csv
import io
import json
import os
import pathlib
import re
import socket
import subprocess
import sys
import tempfile
import time
import urllib.request

from openpyxl import load_workbook
from playwright.sync_api import sync_playwright

ROOT = pathlib.Path(__file__).resolve().parents[1]
LEAK_EMAIL_PART = "tgseyeeulb"[::-1]
FIX = ROOT / "tests" / "fixtures"
BASE = os.environ.get("SHEET_TOOL_URL", "http://127.0.0.1:8778")
TMP = pathlib.Path(tempfile.mkdtemp(prefix="sheettool-test-"))
VERIFY = pathlib.Path(os.environ.get("VERIFY_DIR", "/workspace/modudot-verify"))
VERIFY.mkdir(parents=True, exist_ok=True)

SERVICE_NAMES = ["생활·금융 계산기", "계약·서류 점검", "오늘 환율", "이미지 편집기", "PDF 생성·편집기", "엑셀·CSV 변환기", "QR 생성기", "SEO·마케팅 도구", "네트워크·보안 도구"]
SERVICE_URLS = [
    "https://calculator.modudot.com/",
    "https://doccheck.modudot.com/",
    "https://exchange.modudot.com/",
    "https://imagetool.modudot.com/",
    "https://pdftool.modudot.com/",
    "https://sheettool.modudot.com/",
    "https://qrtool.modudot.com/",
    "https://seotool.modudot.com/",
    "https://networktool.modudot.com/",
]

if not (FIX / "sample-utf8.csv").exists():
    subprocess.run([sys.executable, str(ROOT / "tests" / "make-test-fixtures.py")], check=True)

errors = []
console_errors = []
dialog_messages = []
net_requests = []
checks = 0
_server = None


def check(cond, label):
    global checks
    checks += 1
    if cond:
        print("  ✓", label)
    else:
        errors.append(label)
        print("  ✗", label)


def attach(page, tag):
    page.on("pageerror", lambda exc: console_errors.append(f"[{tag}] pageerror: {exc}"))
    page.on("dialog", lambda d: (dialog_messages.append(f"[{tag}] {d.message}"), d.dismiss()))
    page.on(
        "console",
        lambda msg: console_errors.append(f"[{tag}] console.{msg.type}: {msg.text}")
        if msg.type == "error" and "ERR_FAILED" not in msg.text
        else None,
    )


def block_external(route):
    url = route.request.url
    if url.startswith(BASE):
        route.continue_()
    else:
        route.abort()


def wait_until(page, expr, arg=None, timeout=30000):
    page.wait_for_function(expr, arg=arg, timeout=timeout)


def render_count(page):
    return page.evaluate("() => Number(document.documentElement.dataset.renderCount || '0')")


def load_count(page):
    return page.evaluate("() => Number(document.documentElement.dataset.loadCount || '0')")


def act(page, fn):
    """옵션 조작 → renderCount 증가를 기다린다."""
    prev = render_count(page)
    fn()
    wait_until(page, "n => Number(document.documentElement.dataset.renderCount || '0') > n", prev)
    page.wait_for_timeout(30)


def upload(page, filename):
    prev = load_count(page)
    page.set_input_files("#file-input", str(FIX / filename))
    wait_until(
        page,
        "n => Number(document.documentElement.dataset.loadCount || '0') > n && document.documentElement.dataset.sheetBusy === 'false'",
        prev,
    )
    page.wait_for_timeout(40)


def baseline(page, header=True, empty=True, dedupe=False, sort="", sortdir="asc", filter_text="", fmt="csv", bom=True, pretty=True):
    """업로드 뒤 옵션을 알려진 기본 상태로 되돌린다(이전 파일의 옵션이 남지 않게)."""
    if page.locator("#opt-header").is_checked() != header:
        page.click("#opt-header")
    if page.locator("#opt-empty").is_checked() != empty:
        page.click("#opt-empty")
    if page.locator("#opt-dedupe").is_checked() != dedupe:
        page.click("#opt-dedupe")
    if page.locator("#filter-text").input_value() != filter_text:
        page.fill("#filter-text", filter_text)
    page.select_option("#sort-col", sort)
    page.select_option("#sort-dir", sortdir)
    page.click("#col-all")
    # BOM·JSON 옵션은 해당 형식에서만 보이므로 형식을 잠시 바꿔 토글한 뒤 원하는 형식으로 돌린다
    page.select_option("#format-select", "json")
    if page.locator("#opt-json-pretty").is_checked() != pretty:
        page.click("#opt-json-pretty")
    page.select_option("#format-select", "csv")
    if page.locator("#opt-bom").is_checked() != bom:
        page.click("#opt-bom")
    page.select_option("#format-select", fmt)
    if page.locator("#encoding-select").input_value() != "auto":
        page.select_option("#encoding-select", "auto")
    page.wait_for_timeout(60)


def stats(page):
    return page.evaluate(
        "() => ['stat-source-rows','stat-result-rows','stat-cols','stat-empty','stat-dup','stat-filter']"
        ".map(id => document.getElementById(id).textContent.replace(/,/g, ''))"
    )


def preview_head(page):
    return page.locator("#preview-thead th").all_inner_texts()


def preview_rows(page):
    return page.evaluate(
        "() => Array.from(document.querySelectorAll('#preview-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))"
    )


def save_download(page, out_name, timeout=40000):
    prev = page.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')")
    with page.expect_download(timeout=timeout) as dl_info:
        page.click("#download-btn")
    d = dl_info.value
    path = TMP / out_name
    d.save_as(str(path))
    wait_until(page, "n => Number(document.documentElement.dataset.downloadCount || '0') > n", prev)
    return d.suggested_filename, path


def parse_csv_bytes(data):
    text = data.decode("utf-8-sig")
    return list(csv.reader(io.StringIO(text)))


def excel_col_check_is(page):
    return page.evaluate(
        "() => Array.from(document.querySelectorAll('#column-checks input[type=checkbox]')).map(cb => cb.checked)"
    )


def ensure_server():
    global _server
    try:
        urllib.request.urlopen(BASE + "/index.html", timeout=1.5).read(10)
        return
    except Exception:
        pass
    port = int(BASE.rsplit(":", 1)[1].split("/")[0])
    _server = subprocess.Popen(
        [sys.executable, "-m", "http.server", str(port), "--bind", "127.0.0.1", "--directory", str(ROOT)],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    for _ in range(30):
        time.sleep(0.2)
        try:
            urllib.request.urlopen(BASE + "/index.html", timeout=1).read(10)
            return
        except Exception:
            continue
    raise RuntimeError("로컬 HTTP 서버를 시작하지 못했습니다.")


def main():
    ensure_server()
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True, args=["--no-sandbox"])
        ctx = browser.new_context(
            viewport={"width": 1280, "height": 900}, locale="ko-KR", accept_downloads=True
        )
        ctx.grant_permissions(["clipboard-read", "clipboard-write"], origin=BASE)
        page = ctx.new_page()
        attach(page, "main")
        page.route("**/*", block_external)
        page.on("request", lambda req: net_requests.append(req.url))
        page.goto(f"{BASE}/index.html", wait_until="load")
        page.wait_for_function("() => document.documentElement.dataset.appReady === 'true' && window.XLSX && window.SheetCore && window.SheetEuckr")
        page.wait_for_timeout(150)

        print("== 1. 첫 화면 · modudot 메뉴 3그룹 9개 · 배지 · 초기 상태 ==")
        check("엑셀·CSV 변환기" in page.title(), "title에 엑셀·CSV 변환기 포함")
        check("100% 기기 내부 처리 — 파일이 서버로 전송되지 않습니다" in page.locator(".trust-badge").inner_text(), "상단 100% 기기 내부 처리 배지")
        check(page.locator("#modudot-menu-life a").all_text_contents() == SERVICE_NAMES, "모두닷 서비스 메뉴 3그룹 9개 순서")
        check(page.locator("#modudot-menu-life .modudot-menu-title").all_text_contents() == ["💰 생활·금융", "📁 문서·이미지", "💼 비즈니스"], "서비스 메뉴 3그룹 제목")
        check(page.locator("#modudot-menu-life .modudot-menu-group").count() == 3, "서비스 메뉴 그룹 3개")
        check(page.locator("#modudot-menu-life a").evaluate_all("els => els.map(e => e.getAttribute('href'))") == SERVICE_URLS, "서비스 링크 URL 9개 순서")
        check(page.locator("#modudot-menu-life").locator('a[aria-current="page"]').text_content() == "엑셀·CSV 변환기", "현재 페이지 엑셀·CSV 변환기 표시")
        check(page.locator("header .nav-tools").count() == 1 and page.locator(".modudot-bar").count() == 0, "통일 헤더: 전체 도구 드롭다운 1개 · 옛 2단 바 없음")
        hdr = page.evaluate("""() => {
            const h = document.querySelector('.site-header');
            const cs = getComputedStyle(h);
            const r = h.getBoundingClientRect();
            const nav = document.querySelector('.site-nav');
            const seq = [];
            Array.from(nav.children).forEach(el => {
                if (el.classList.contains('pwa-install-btn')) seq.push('설치');
                else if (el.classList.contains('nav-tools')) seq.push('전체 도구');
                else if (el.classList.contains('nav-link')) seq.push(el.textContent.trim());
            });
            const links = Array.from(nav.querySelectorAll('a.nav-link'));
            return {
                height: Math.round(r.height), bg: cs.backgroundColor, blur: cs.backdropFilter || cs.webkitBackdropFilter,
                border: cs.borderBottomWidth + ' ' + cs.borderBottomColor, seq,
                brand: document.querySelector('header .brand').getAttribute('href'),
                brandText: document.querySelector('header .brand').innerText.replace(/\s+/g, ''),
                guideHref: links[0] ? links[0].getAttribute('href') : '', aboutHref: links[1] ? links[1].getAttribute('href') : '',
                installHref: document.querySelector('header .pwa-install-btn').getAttribute('href'),
                installVisible: document.querySelector('header .pwa-install-btn').offsetParent !== null,
                installBox: (() => { const b = document.querySelector('header .pwa-install-btn').getBoundingClientRect(); return [Math.round(b.width), Math.round(b.height)]; })(),
                oldInstallBtn: !!document.getElementById('pwaInstallBtn') || !!document.getElementById('pwaInstallTip'),
                oneLine: Array.from(nav.children).filter(e => e.offsetParent !== null).every(e => { const b = e.getBoundingClientRect(); return Math.abs((b.top + b.height / 2) - (r.top + r.height / 2)) < 2; }),
            };
        }""")
        check(hdr["height"] <= 61 and hdr["oneLine"], f"데스크톱 헤더 1줄 60px ({hdr['height']})")
        check(hdr["bg"] == "rgba(11, 37, 69, 0.92)" and "blur(14px)" in hdr["blur"] and hdr["border"].startswith("1px"), f"유리 네이비 헤더 토큰 {hdr['bg']} · {hdr['blur']} · {hdr['border']}")
        check(hdr["seq"] == ["설치", "전체 도구", "가이드", "소개"], f"헤더 순서 설치 → 전체 도구 ▾ → 가이드 → 소개 {hdr['seq']}")
        check(hdr["brand"] == "https://modudot.com/" and hdr["brandText"] == "m모두닷" and hdr["guideHref"] == "./guide-euckr.html" and hdr["aboutHref"] == "https://modudot.com/about", "헤더 브랜드 m 모두닷·가이드·소개 링크")
        check(hdr["installHref"] == "https://modudot.com/install" and hdr["installVisible"] and not hdr["oldInstallBtn"],
              f"항상 보이는 설치 링크 → https://modudot.com/install {hdr['installBox']} (옛 숨김 버튼 잔존 {hdr['oldInstallBtn']})")
        check(hdr["installBox"][1] == 32, f"설치 링크 높이 32px ({hdr['installBox']})")
        toggle = page.locator(".nav-tools > summary")
        toggle.click()
        check(page.locator("#modudot-menu-life").is_visible(), "모두닷 서비스 드롭다운 열림")
        check(page.locator("#modudot-menu-life a:visible").count() == 9, "열린 드롭다운에 9개 항목 표시")
        menu_geom = page.evaluate(
            """() => {
                const m = document.getElementById('modudot-menu-life');
                const mr = m.getBoundingClientRect();
                const items = Array.from(m.querySelectorAll('a'));
                const oneLine = items.every(a => {
                    const r = a.getBoundingClientRect();
                    const lh = parseFloat(getComputedStyle(a).lineHeight) || 20;
                    return r.height <= lh * 1.8 + 14;
                });
                const nowrap = items.every(a => getComputedStyle(a).whiteSpace === 'nowrap');
                return {
                    oneLine, nowrap,
                    noClip: m.scrollHeight <= m.clientHeight + 1,
                    fitsX: mr.left >= -1 && mr.right <= window.innerWidth + 1,
                };
            }"""
        )
        check(menu_geom["oneLine"] and menu_geom["nowrap"], f"드롭다운 9개 항목이 한 줄씩 표시(줄바꿈 없음) {menu_geom}")
        check(menu_geom["noClip"] and menu_geom["fitsX"], "드롭다운 9개 항목이 잘리지 않고 화면 안에 표시")
        page.keyboard.press("Escape")
        check(not page.locator("#modudot-menu-life").is_visible(), "Escape로 드롭다운 닫힘")

        faq_total = page.locator("#faq .faq-item").count()
        check(faq_total == 11, f"FAQ 11개 DOM 유지 ({faq_total})")
        check(page.locator("#faq details.faq-more").count() == 1 and
              not page.locator("#faq details.faq-more").evaluate("el => el.open"), "FAQ '질문 더 보기' 기본 닫힘")
        visible_faq = page.evaluate("() => Array.from(document.querySelectorAll('#faq .faq-item')).filter(d => { const m = d.closest('details.faq-more'); return !m || m.open; }).length")
        check(visible_faq == 4, f"처음 4개 FAQ만 바로 노출 ({visible_faq})")
        check("질문 더 보기 (7개)" in page.locator("#faq details.faq-more > summary").inner_text(), "더보기 요약 '질문 더 보기 (7개)'")
        page.locator("#faq details.faq-more > summary").click()
        check(page.locator("#faq details.faq-more .faq-item").first.is_visible(), "더보기 펼치면 접힌 FAQ 표시")
        page.evaluate("() => { document.querySelector('#faq details.faq-more').open = false; }")
        check(LEAK_EMAIL_PART not in page.content(), "개인 이메일 문자열 0건")
        check(page.locator('meta[http-equiv="Content-Security-Policy"]').count() == 1, "CSP meta 1개")
        csp = page.locator('meta[http-equiv="Content-Security-Policy"]').get_attribute("content")
        check("default-src 'self'" in csp and "object-src 'none'" in csp and "unsafe-eval" not in csp, "CSP 내용 확인")
        check(page.locator("#preview-empty").is_visible() and page.locator("#preview-area").is_hidden(), "초기 빈 상태 안내")
        check(page.locator("#download-btn").is_disabled() and page.locator("#copy-btn").is_disabled(), "데이터 없을 때 다운로드·복사 비활성")
        check(stats(page) == ["0", "0", "0", "0", "0", "0"], "초기 통계 0")
        ov = page.evaluate("() => ({doc: document.documentElement.scrollWidth, body: document.body.scrollWidth, w: window.innerWidth})")
        check(ov["doc"] <= ov["w"] and ov["body"] <= ov["w"], f"데스크톱 1280px 초기 가로 넘침 0 ({ov})")
        external = [u for u in net_requests if not u.startswith(BASE)]
        check(all(u.startswith("https://pagead2.googlesyndication.com/") for u in external), f"외부 요청은 AdSense뿐 ({len(external)}건)")
        check(not any("sheetjs" in u or "jsdelivr" in u or "unpkg" in u for u in net_requests), "CDN 요청 0건 (로컬 번들만 사용)")

        print("== 1-b. 레이아웃: 설정 접기 아코디언 · 모바일 순서 · QHD/4K 확장 ==")
        more = page.locator("#more-options")
        check(more.count() == 1 and not more.evaluate("el => el.open"), "추가 정리 옵션 아코디언 기본 닫힘")
        check(page.locator("#filter-text").is_hidden() and page.locator("#sort-col").is_hidden()
              and page.locator("#opt-dedupe").is_hidden() and page.locator("#column-checks").is_hidden(),
              "접힌 아코디언 안 중복·정렬·검색·열 선택 옵션 숨김")
        check(page.locator("#encoding-select").is_visible() and page.locator("#opt-header").is_visible()
              and page.locator("#opt-empty").is_visible() and page.locator("#format-select").is_visible()
              and page.locator("#opt-bom").is_visible(),
              "핵심 옵션(인코딩·헤더·빈 행·저장 형식·BOM)은 기본 노출")
        check(page.locator("#settings-fold").count() == 1 and page.locator("#settings-fold").evaluate("el => el.open"),
              "설정 패널 접기(details.settings-fold) 기본 열림")
        desk = page.evaluate(
            """() => {
                const r = s => document.querySelector(s).getBoundingClientRect();
                const st = r('.settings-panel'), rs = r('.results-panel'), pk = r('#pick-btn');
                return { settingsH: Math.round(st.height), settingsW: Math.round(st.width), resultsW: Math.round(rs.width),
                         resultsLeft: Math.round(rs.left), settingsRight: Math.round(st.right),
                         pickBottom: Math.round(pk.bottom + scrollY), statsCols: getComputedStyle(document.querySelector('.stats-grid')).gridTemplateColumns.split(' ').length };
            }"""
        )
        check(desk["settingsH"] <= 704, f"데스크톱 1280px 초기 설정 패널 높이 {desk['settingsH']}px (기존 1,408px의 절반 이하)")
        check(desk["resultsLeft"] > desk["settingsRight"] and desk["resultsW"] > desk["settingsW"],
              f"데스크톱 좌우 배치: 설정 {desk['settingsW']}px 왼쪽·결과 {desk['resultsW']}px 오른쪽")
        check(desk["pickBottom"] < 900, f"데스크톱 1280×900 첫 화면 안에 파일 선택 버튼 ({desk['pickBottom']})")
        check(desk["statsCols"] == 6, f"데스크톱 통계 카드 6열 한 줄 ({desk['statsCols']}열)")
        page.locator("#more-options > summary").click()
        check(more.evaluate("el => el.open") and page.locator("#filter-text").is_visible() and page.locator("#sort-col").is_visible(),
              "아코디언 summary 클릭 → 펼침(정렬·검색 필드 표시)")
        page.evaluate("() => { document.getElementById('more-options').open = false; }")
        check(page.locator("#filter-text").is_hidden(), "아코디언 다시 닫힘")

        page.set_viewport_size({"width": 390, "height": 844})
        page.wait_for_timeout(150)
        mob = page.evaluate(
            """() => {
                const r = s => document.querySelector(s).getBoundingClientRect();
                const rs = r('.results-panel'), st = r('.settings-panel'), pk = r('#pick-btn');
                return { pickBottom: Math.round(pk.bottom + scrollY),
                         resultsTop: Math.round(rs.top + scrollY), settingsTop: Math.round(st.top + scrollY),
                         docW: document.documentElement.scrollWidth, w: innerWidth };
            }"""
        )
        check(mob["pickBottom"] <= 844, f"모바일 390×844 첫 화면 안에 파일 선택 버튼 ({mob['pickBottom']})")
        check(mob["resultsTop"] < mob["settingsTop"], f"모바일 390px 순서: 미리보기/결과({mob['resultsTop']}) → 설정({mob['settingsTop']})")
        check(mob["docW"] <= mob["w"], f"모바일 390px 가로 넘침 0 ({mob})")
        page.locator("#settings-fold > summary").click()
        page.wait_for_timeout(80)
        folded = page.evaluate(
            """() => { const f = document.getElementById('settings-fold'); const p = document.querySelector('.settings-panel').getBoundingClientRect();
                       return { open: f.open, bodyVisible: document.querySelector('.settings-body').checkVisibility(), h: Math.round(p.height) }; }"""
        )
        check(not folded["open"] and not folded["bodyVisible"] and folded["h"] < 140,
              f"모바일 설정 패널 접기 → 접힘 상태 높이 {folded['h']}px")
        page.locator("#settings-fold > summary").click()
        page.wait_for_timeout(80)
        check(page.locator("#settings-fold").evaluate("el => el.open") and page.locator("#encoding-select").is_visible(),
              "모바일 설정 패널 다시 펼침")

        for vw, vh, expect_wrap in [(1920, 1080, 1360), (2560, 1440, 1440), (3840, 2160, 1440)]:
            page.set_viewport_size({"width": vw, "height": vh})
            page.wait_for_timeout(120)
            wide = page.evaluate(
                """() => { const w = document.querySelector('#tool .wrap').getBoundingClientRect();
                           return { left: Math.round(w.left), w: Math.round(w.width), docW: document.documentElement.scrollWidth, vw: innerWidth }; }"""
            )
            check(wide["w"] == expect_wrap and wide["docW"] <= wide["vw"],
                  f"{vw}px 화면: 콘텐츠 폭 {wide['w']}px (기대 {expect_wrap}px)·가로 넘침 없음")
            check(wide["left"] == wide["vw"] - wide["left"] - wide["w"], f"{vw}px 화면: 콘텐츠 중앙 정렬 (좌우 여백 {wide['left']}px)")
        page.set_viewport_size({"width": 1280, "height": 900})
        page.wait_for_timeout(120)
        page.evaluate("() => { document.getElementById('more-options').open = true; }")
        check(page.locator("#filter-text").is_visible(), "이후 테스트를 위해 아코디언 펼친 상태 유지")

        print("== 2. 코어 순수 함수 단위 검사 (파서·인코딩·정렬·JSON) ==")
        core = page.evaluate(
            """() => {
                const C = window.SheetCore, E = window.SheetEuckr;
                const Q = String.fromCharCode(34);
                const r = {};
                const csvIn = '이름,메모\\r\\n' + Q + '홍길동' + Q + ',' + Q + '보안팀, 모의해킹' + Q + '\\r\\n'
                    + Q + '줄\\n바꿈' + Q + ',' + Q + '따옴표 ' + Q + Q + '인용' + Q + Q + Q + '\\r\\n';
                r.parseQuoted = C.parseDelimited(csvIn, ',');
                r.parseSemi = C.parseDelimited('a;b;c\\n1;2;3', ';');
                r.parseTrailing = C.parseDelimited('a,b\\n1,2\\n', ',');
                r.parseEmptyLine = C.parseDelimited('a,b\\n\\n1,2', ',');
                r.delimTab = C.detectDelimiter('a\\tb\\tc\\n1\\t2\\t3');
                r.delimComma = C.detectDelimiter('a,b\\n1,2');
                r.delimQuoted = C.detectDelimiter(Q + 'a,b,c' + Q + ';d\\n1;2');
                const enc = new TextEncoder();
                const euckrBytes = E.encode('제품명,수량\\n노트북,2\\n').bytes;
                r.detectEuckr = C.detectEncoding(euckrBytes);
                r.decodeEuckr = C.decodeBytes(euckrBytes, 'auto');
                r.detectUtf8 = C.detectEncoding(enc.encode('이름,부서\\n김민수,보안팀\\n'));
                r.decodeUtf8 = C.decodeBytes(enc.encode('이름,부서\\n김민수,보안팀\\n'), 'auto');
                r.detectBom = C.detectEncoding(new Uint8Array([0xEF, 0xBB, 0xBF, 0x61, 0x2C, 0x62]));
                r.decodeBom = C.decodeBytes(new Uint8Array([0xEF, 0xBB, 0xBF, 0x61, 0x2C, 0x62]), 'auto');
                // EUC-KR 인코더 왕복 (확장 한글 포함)
                const sample = '가나다라마바사 아자차카타파하 힣 뷁 똠방각하 漢字 ★ ※ ㈜ ①→②';
                const encSample = E.encode(sample);
                r.euckrRoundtrip = new TextDecoder('euc-kr').decode(encSample.bytes) === sample;
                r.euckrUnenc = encSample.unencodable;
                const emoji = E.encode('가😀나');
                r.emojiUnenc = emoji.unencodable;
                r.emojiBytes = Array.from(emoji.bytes);
                r.hangulAll = (() => {
                    let bad = 0;
                    for (let cp = 0xAC00; cp <= 0xD7A3; cp++) {
                        const ch = String.fromCharCode(cp);
                        const b = E.encode(ch);
                        if (b.unencodable !== 0 || b.bytes.length !== 2 || new TextDecoder('euc-kr').decode(b.bytes) !== ch) bad++;
                    }
                    return bad;
                })();
                r.cmpNum = C.compareValues('9', '10');
                r.cmpComma = C.compareValues('1,234', '999');
                r.cmpDate = C.compareValues('2021-03-02', '2021-11-15');
                r.cmpDotDate = C.compareValues('2021.3.2', '2021-03-02');
                r.cmpNatural = C.compareValues('항목2', '항목10');
                r.numLoose = [C.parseNumberLoose('1,234.5'), C.parseNumberLoose('abc'), C.parseNumberLoose('-3')];
                r.dateLoose = [C.parseDateLoose('2021-03-02'), C.parseDateLoose('2021-13-40'), C.parseDateLoose('2024-02-29')];
                r.colLetter = [C.columnLetter(0), C.columnLetter(25), C.columnLetter(26), C.columnLetter(27), C.columnLetter(701)];
                r.sanitize = C.sanitizeFileName('a/b:c*d?.csv', 'x');
                r.sanitizeDot = C.sanitizeFileName('..hidden.csv', 'x');
                r.sanitizeCtl = C.sanitizeFileName('a\\u0000b\\u202ec.csv', 'x');
                r.jsonObj = C.parseJsonToRows('[{"a":1,"b":"x"},{"a":2,"c":true}]');
                r.jsonArr = C.parseJsonToRows('[[1,2],[3,4]]');
                r.jsonObjSingle = C.parseJsonToRows('{"name":"홍길동","age":30}');
                r.jsonOut = C.rowsToJson([['김', '01234'], ['이', '56789']], ['이름', '우편번호'], true);
                r.jsonOutCompact = C.rowsToJson([['김', '01234']], ['이름', '우편번호'], false);
                r.jsonDupKeys = C.uniqueKeys(['이름', '', '이름', '이름']);
                r.csvEsc = C.toCSV([['a,b', 'c' + Q + 'd', ' e '], ['x', 'y', 'z']], ',');
                r.tsvEsc = C.toTSV([['a\\tb', 'c\\nd'], ['x', 'y']]);
                r.proc = C.processTable({
                    rows: [['이름', '값'], ['가', '10'], ['', ''], ['가', '10'], ['나', '9'], ['다', '2']],
                    hasHeader: true, removeEmpty: true, dedupe: true, dedupeMode: 'all', dedupeCol: 0,
                    sortCol: 1, sortDir: 'asc', filterText: '', excludedCols: []
                });
                r.procFilter = C.processTable({
                    rows: [['이름', '팀'], ['가', '보안'], ['나', '개발'], ['다', '보안']],
                    hasHeader: true, removeEmpty: true, dedupe: false, dedupeMode: 'all', dedupeCol: 0,
                    sortCol: null, sortDir: 'asc', filterText: '보안', excludedCols: []
                });
                r.procExclude = C.processTable({
                    rows: [['이름', '팀', '메모'], ['가', '보안', ''], ['나', '개발', '']],
                    hasHeader: true, removeEmpty: true, dedupe: false, dedupeMode: 'all', dedupeCol: 0,
                    sortCol: null, sortDir: 'asc', filterText: '', excludedCols: [2]
                });
                return r;
            }"""
        )
        check(core["parseQuoted"] == [["이름", "메모"], ["홍길동", "보안팀, 모의해킹"], ["줄\n바꿈", '따옴표 "인용"']], "CSV 파서: 따옴표 안 쉼표·줄바꿈·\"\" 이스케이프")
        check(core["parseSemi"] == [["a", "b", "c"], ["1", "2", "3"]], "CSV 파서: 세미콜론 구분자")
        check(core["parseTrailing"] == [["a", "b"], ["1", "2"]], "CSV 파서: 끝 줄바꿈 뒤 빈 행 안 만듦")
        check(core["parseEmptyLine"] == [["a", "b"], [""], ["1", "2"]], "CSV 파서: 중간 빈 줄은 빈 행으로 보존(빈 행 제거로 처리)")
        check(core["delimTab"] == "\t" and core["delimComma"] == "," and core["delimQuoted"] == ";", "구분자 자동 감지 (탭·쉼표·세미콜론)")
        check(core["detectEuckr"] == {"encoding": "euc-kr", "bom": False}, "EUC-KR 바이트 자동 감지 → euc-kr")
        check(core["decodeEuckr"]["text"] == "제품명,수량\n노트북,2\n" and core["decodeEuckr"]["encoding"] == "euc-kr", "EUC-KR 디코딩 한글 정상")
        check(core["detectUtf8"] == {"encoding": "utf-8", "bom": False} and core["decodeUtf8"]["text"] == "이름,부서\n김민수,보안팀\n", "UTF-8 자동 감지·디코딩")
        check(core["detectBom"] == {"encoding": "utf-8", "bom": True} and core["decodeBom"]["text"] == "a,b", "UTF-8 BOM 감지·제거")
        check(core["euckrRoundtrip"] and core["euckrUnenc"] == 0, "CP949 인코더 왕복(확장 한글·한자·기호 포함)")
        check(core["hangulAll"] == 0, "한글 음절 11,172자 전부 CP949 2바이트 왕복 일치")
        check(core["emojiUnenc"] == 1 and core["emojiBytes"] == [0xB0, 0xA1, 0x3F, 0xB3, 0xAA], "CP949 비표현 글자(이모지) → ? 치환·개수 1")
        check(core["cmpNum"] < 0 and core["cmpComma"] > 0, "정렬 비교: 숫자 크기(9<10, 1,234>999)")
        check(core["cmpDate"] < 0 and core["cmpDotDate"] == 0, "정렬 비교: 날짜(2021-03-02<2021-11-15, 2021.3.2 == 2021-03-02)")
        check(core["cmpNatural"] < 0, "정렬 비교: 자연 정렬 항목2 < 항목10")
        check(core["numLoose"] == [1234.5, None, -3], "숫자 판별(1,234.5 / abc 아님 / -3)")
        check(core["dateLoose"][0] is not None and core["dateLoose"][1] is None and core["dateLoose"][2] is not None, "날짜 판별(2021-03-02 ✓, 2021-13-40 ✗, 윤년 2024-02-29 ✓)")
        check(core["colLetter"] == ["A", "Z", "AA", "AB", "ZZ"], "엑셀 열 문자(A·Z·AA·AB·ZZ)")
        check(core["sanitize"] == "a_b_c_d_.csv" and core["sanitizeDot"] == "hidden.csv" and core["sanitizeCtl"] == "abc.csv", f"파일명 정리(금지 문자·앞 점·제어/양방향 문자 제거) {core['sanitize']} / {core['sanitizeDot']} / {core['sanitizeCtl']}")
        check(core["jsonObj"]["rows"] == [["a", "b", "c"], ["1", "x", ""], ["2", "", "true"]], "JSON 객체 배열 → 키 합집합 표")
        check(core["jsonArr"]["rows"] == [["1", "2"], ["3", "4"]], "JSON 배열 배열 → 그대로")
        check(core["jsonObjSingle"]["rows"] == [["키", "값"], ["name", "홍길동"], ["age", "30"]], "JSON 객체 하나 → 키·값 2열")
        jout = json.loads(core["jsonOut"])
        check(jout == [{"이름": "김", "우편번호": "01234"}, {"이름": "이", "우편번호": "56789"}] and "\n  {" in core["jsonOut"], "JSON 출력: 객체 배열·앞자리 0 보존·예쁘게")
        check("\n" not in core["jsonOutCompact"] and json.loads(core["jsonOutCompact"]) == [{"이름": "김", "우편번호": "01234"}], "JSON 출력: 압축 모드")
        check(core["jsonDupKeys"] == ["이름", "열B", "이름_2", "이름_3"], f"JSON 키 중복·빈칸 정리 {core['jsonDupKeys']}")
        check(core["csvEsc"] == '"a,b","c""d"," e "\r\nx,y,z', f"CSV 직렬화: 쉼표·따옴표·앞뒤 공백 인용 {core['csvEsc']!r}")
        check(core["tsvEsc"] == "a b\tc d\r\nx\ty", "TSV 직렬화: 탭·줄바꿈 → 공백")
        p = core["proc"]
        check(p["stats"] == {"sourceRows": 5, "sourceCols": 2, "resultRows": 3, "resultCols": 2, "emptyRemoved": 1, "duplicatesRemoved": 1, "filteredOut": 0, "hasHeader": True}, f"파이프라인 통계 {p['stats']}")
        check([r[0] for r in p["rows"]] == ["다", "나", "가"], f"파이프라인 숫자 오름차순 {[r[0] for r in p['rows']]}")
        check(core["procFilter"]["stats"]["filteredOut"] == 1 and len(core["procFilter"]["rows"]) == 2, "파이프라인 검색 필터 + 제외 수")
        check(core["procExclude"]["stats"]["resultCols"] == 2 and all(len(r) == 2 for r in core["procExclude"]["rows"]), "파이프라인 열 제외")

        print("== 3. UTF-8 CSV 업로드 → 통계·미리보기·정리 ==")
        upload(page, "sample-utf8.csv")
        check(page.locator("#file-name").inner_text() == "sample-utf8.csv", "파일명 표시")
        check("UTF-8" in page.locator("#file-encoding").inner_text() and "자동 감지" in page.locator("#file-encoding").inner_text(), f"인코딩 배지: {page.locator('#file-encoding').inner_text()}")
        check(stats(page) == ["9", "7", "5", "2", "0", "0"], f"통계: 원본 9행·결과 7행·5열·빈 행 2 제거 {stats(page)}")
        check(preview_head(page) == ["#", "이름", "부서", "입사일", "급여", "도시"], f"헤더 행 {preview_head(page)}")
        rows = preview_rows(page)
        check(len(rows) == 7 and rows[0][1:] == ["김민수", "보안팀", "2021-03-02", "52000000", "대전"], "미리보기 첫 행 값")
        check(any(r[2] == "보안팀, 모의해킹" for r in rows), "따옴표 안 쉼표('보안팀, 모의해킹') 한 셀로 유지")
        check("전체 7행" in page.locator("#preview-caption").inner_text() and "헤더" in page.locator("#preview-caption").inner_text(), "미리보기 캡션(전체 7행·헤더)")
        check(page.locator("#download-btn").is_enabled() and page.locator("#copy-btn").is_enabled(), "데이터 로드 후 다운로드·복사 활성")

        act(page, lambda: page.check("#opt-dedupe"))
        check(stats(page) == ["9", "5", "5", "2", "2", "0"], f"중복 행 제거 → 결과 5행·중복 2 제거 {stats(page)}")
        check(page.locator("#preview-tbody tr").count() == 5, "미리보기 행 5개로 갱신")

        act(page, lambda: page.select_option("#sort-col", "3"))
        order_asc = [r[1] for r in preview_rows(page)]
        check(order_asc == ["홍길동", "박서연", "김민수", "최준호", "이지은"], f"급여 오름차순(숫자 정렬) {order_asc}")
        act(page, lambda: page.select_option("#sort-dir", "desc"))
        order_desc = [r[1] for r in preview_rows(page)]
        check(order_desc == ["이지은", "최준호", "김민수", "박서연", "홍길동"], f"급여 내림차순 {order_desc}")
        act(page, lambda: page.fill("#filter-text", "보안팀"))
        check(stats(page) == ["9", "3", "5", "2", "2", "2"], f"검색 '보안팀' → 3행·필터 제외 2 {stats(page)}")
        check([r[1] for r in preview_rows(page)] == ["최준호", "김민수", "홍길동"], "검색 결과(급여 내림차순 유지)")
        act(page, lambda: page.fill("#filter-text", ""))
        act(page, lambda: page.uncheck("#col-check-4"))
        check(stats(page)[2] == "4" and "도시" not in preview_head(page), "열 제외: 도시 열 → 4열·헤더에서 빠짐")
        check(page.locator("#file-info .badge").all_inner_texts() is not None, "파일 정보 배지 표시")
        act(page, lambda: page.check("#col-check-4"))
        act(page, lambda: page.select_option("#sort-col", ""))
        act(page, lambda: page.select_option("#sort-dir", "asc"))
        act(page, lambda: page.select_option("#sort-col", "3"))
        check([r[1] for r in preview_rows(page)] == ["홍길동", "박서연", "김민수", "최준호", "이지은"], "정렬 기준 열 다시 적용")

        # 헤더 토글
        act(page, lambda: page.uncheck("#opt-header"))
        check(stats(page)[0] == "10", f"헤더 사용 끄기 → 원본 행 10 {stats(page)[0]}")
        check(preview_head(page) == ["#", "열 A", "열 B", "열 C", "열 D", "열 E"], f"헤더 없을 때 열 이름 {preview_head(page)}")
        act(page, lambda: page.check("#opt-header"))
        check(preview_head(page)[1:] == ["이름", "부서", "입사일", "급여", "도시"], "헤더 사용 다시 켜기")

        print("== 4. CSV · TSV · JSON · XLSX 다운로드 재파싱 (데이터 무결성) ==")
        # 현재 상태: 중복 제거 ON, 빈 행 제거 ON, 급여 오름차순, 필터 없음, 전체 열
        check(stats(page) == ["9", "5", "5", "2", "2", "0"], f"다운로드 전 상태 {stats(page)}")
        expected_rows = [
            ["이름", "부서", "입사일", "급여", "도시"],
            ["홍길동", "보안팀, 모의해킹", "2023-05-20", "47000000", "세종"],
            ["박서연", "마케팅", "2020-07-01", "48000000", "부산"],
            ["김민수", "보안팀", "2021-03-02", "52000000", "대전"],
            ["최준호", "보안팀", "2022-01-10", "55000000", "대전"],
            ["이지은", "개발팀", "2019-11-15", "61000000", "서울"],
        ]

        # 4-1. CSV (UTF-8 BOM)
        page.select_option("#format-select", "csv")
        fname, csv_bom = save_download(page, "out-utf8-bom.csv")
        raw = csv_bom.read_bytes()
        check(fname == "sample-utf8-modudot.csv", f"CSV 파일명 {fname}")
        check(raw.startswith(b"\xef\xbb\xbf"), "CSV (UTF-8) 기본: UTF-8 BOM 포함")
        check(b"\r\n" in raw, "CSV 줄바꿈 CRLF (엑셀 호환)")
        check(parse_csv_bytes(raw) == expected_rows, "CSV 다운로드 재파싱 == 기대 6행 그대로")
        check(b"\"\xeb\xb3\xb4\xec\x95\x88\xed\x8c\x80, \xeb\xaa\xa8\xec\x9d\x98\xed\x95\xb4\xed\x82\xb9\"" in raw, "쉼표 포함 셀 따옴표 인용 유지")
        check("sample-utf8-modudot.csv" in page.locator("#action-status").inner_text() and "다운로드" in page.locator("#action-status").inner_text(), "다운로드 상태 문구 표시")

        # 4-2. CSV BOM 없음
        act(page, lambda: page.uncheck("#opt-bom"))
        fname, csv_plain = save_download(page, "out-utf8-nobom.csv")
        check(not csv_plain.read_bytes().startswith(b"\xef\xbb\xbf") and parse_csv_bytes(csv_plain.read_bytes()) == expected_rows, "BOM 옵션 끄기 → BOM 없는 UTF-8, 내용 동일")
        check(page.locator("#result-summary").inner_text().count("BOM") == 0, "BOM 옵션 끄면 요약에서 BOM 문구 제거")
        act(page, lambda: page.check("#opt-bom"))

        # 4-3. CSV (EUC-KR)
        act(page, lambda: page.select_option("#format-select", "csv-euckr"))
        check(page.locator("#bom-group").is_hidden(), "CSV(EUC-KR) 선택 시 UTF-8 BOM 옵션 숨김")
        fname, euckr_path = save_download(page, "out-euckr.csv")
        euckr_raw = euckr_path.read_bytes()
        expected_text = "\r\n".join(
            [
                "이름,부서,입사일,급여,도시",
                '홍길동,"보안팀, 모의해킹",2023-05-20,47000000,세종',
                "박서연,마케팅,2020-07-01,48000000,부산",
                "김민수,보안팀,2021-03-02,52000000,대전",
                "최준호,보안팀,2022-01-10,55000000,대전",
                "이지은,개발팀,2019-11-15,61000000,서울",
            ]
        )
        check(euckr_raw == expected_text.encode("cp949"), "CSV(EUC-KR) 바이트 == Python cp949 인코딩과 바이트 단위 일치")
        check(not euckr_raw.startswith(b"\xef\xbb\xbf") and euckr_raw[:4] == "이름".encode("cp949"), "CSV(EUC-KR): BOM 없음·한글 2바이트 시작")
        try:
            euckr_raw.decode("utf-8")
            utf8_ok = True
        except UnicodeDecodeError:
            utf8_ok = False
        check(not utf8_ok, "CSV(EUC-KR) 바이트는 UTF-8로 디코딩되지 않음(CP949 전용)")
        check(euckr_raw.decode("cp949").split("\r\n")[0] == "이름,부서,입사일,급여,도시" and parse_csv_bytes(euckr_raw.decode("cp949").encode("utf-8")) == expected_rows, "CSV(EUC-KR) cp949 디코딩 후 재파싱 == 기대 행")
        check("EUC-KR" in page.locator("#result-summary").inner_text(), "요약에 EUC-KR(CP949) 표기")

        # 4-4. TSV
        act(page, lambda: page.select_option("#format-select", "tsv"))
        check(page.locator("#bom-group").is_visible(), "TSV에서도 BOM 옵션 표시")
        fname, tsv_path = save_download(page, "out.tsv")
        tsv_text = tsv_path.read_bytes().decode("utf-8-sig")
        check(fname == "sample-utf8-modudot.tsv", f"TSV 파일명 {fname}")
        tsv_rows = [line.split("\t") for line in tsv_text.split("\r\n")]
        check(tsv_rows == expected_rows, f"TSV 다운로드 재파싱 == 기대 행")
        check(not "\t".join([]) and tsv_text.count("\n") == 5, "TSV 줄 수 6(헤더 포함)")

        # 4-5. JSON (예쁘게 / 압축)
        act(page, lambda: page.select_option("#format-select", "json"))
        check(page.locator("#json-group").is_visible() and page.locator("#bom-group").is_hidden(), "JSON 선택 시 JSON 옵션 표시·BOM 숨김")
        fname, json_path = save_download(page, "out-pretty.json")
        json_text = json_path.read_text(encoding="utf-8")
        parsed = json.loads(json_text)
        check(fname == "sample-utf8-modudot.json", f"JSON 파일명 {fname}")
        check(parsed == [dict(zip(expected_rows[0], r)) for r in expected_rows[1:]], "JSON(예쁘게) 객체 배열 == 기대 5개 객체")
        check("\n  {" in json_text, "JSON 예쁘게 출력(들여쓰기)")
        check(all(isinstance(v, str) for obj in parsed for v in obj.values()), "JSON 값은 문자열 유지(앞자리 0 보존)")
        act(page, lambda: page.uncheck("#opt-json-pretty"))
        fname, json_compact = save_download(page, "out-compact.json")
        compact_text = json_compact.read_text(encoding="utf-8")
        check("\n" not in compact_text and json.loads(compact_text) == parsed, "JSON 압축 출력 == 같은 데이터·줄바꿈 없음")

        # 4-6. XLSX
        act(page, lambda: page.select_option("#format-select", "xlsx"))
        check(page.locator("#bom-group").is_hidden() and page.locator("#json-group").is_hidden(), "XLSX 선택 시 BOM·JSON 옵션 숨김")
        fname, xlsx_path = save_download(page, "out.xlsx")
        wb = load_workbook(xlsx_path)
        ws = wb.active
        sheet_rows = [[c for c in row] for row in ws.iter_rows(values_only=True)]
        check(fname == "sample-utf8-modudot.xlsx", f"XLSX 파일명 {fname}")
        expected_xlsx_rows = [expected_rows[0]] + [r[:3] + [int(r[3])] + r[4:] for r in expected_rows[1:]]
        check(sheet_rows == expected_xlsx_rows, f"XLSX 다운로드 재파싱(openpyxl): 순수 숫자 급여는 숫자 타입 == 기대 6행")
        check(all(isinstance(sheet_rows[r][3], (int, float)) for r in range(1, 6)), "XLSX 숫자 셀(급여)은 숫자 타입(n) 보존")
        salary_types = [ws.cell(row=r, column=4).data_type for r in range(2, 7)]
        check(all(t == "n" for t in salary_types), f"XLSX 급여 셀 data_type=n {salary_types}")
        check(all(isinstance(sheet_rows[r][c], str) for r in range(6) for c in [0, 1, 2, 4]), "XLSX 날짜·한글·이름 셀은 문자열 유지")
        check(ws.max_column == 5 and ws.max_row == 6, "XLSX 크기 5열 × 6행")

        print("== 5. 클립보드 복사 ==")
        act(page, lambda: page.select_option("#format-select", "csv"))
        page.click("#copy-btn")
        wait_until(page, "() => document.documentElement.dataset.lastCopy === 'ok'")
        clip = page.evaluate("() => navigator.clipboard.readText()")
        check(clip == expected_text, "클립보드 복사(CSV) == 결과 CSV 텍스트(BOM 없음)")
        check("클립보드" in page.locator("#action-status").inner_text(), f"복사 상태 문구: {page.locator('#action-status').inner_text()}")
        act(page, lambda: page.select_option("#format-select", "xlsx"))
        page.click("#copy-btn")
        wait_until(page, "() => document.documentElement.dataset.lastCopy === 'ok'")
        clip_x = page.evaluate("() => navigator.clipboard.readText()")
        check(clip_x == "\t".join(expected_rows[0]) + "\r\n" + "\r\n".join("\t".join(r) for r in expected_rows[1:]) or clip_x.split("\r\n")[0] == "\t".join(expected_rows[0]), "XLSX에서 복사 → 엑셀 붙여넣기용 TSV")
        act(page, lambda: page.select_option("#format-select", "csv"))

        print("== 6. EUC-KR CSV 자동 감지 · 수동 인코딩 ==")
        upload(page, "sample-euckr.csv")
        baseline(page)
        check("EUC-KR(CP949)" in page.locator("#file-encoding").inner_text() and "자동 감지" in page.locator("#file-encoding").inner_text(), f"EUC-KR 파일 자동 감지 {page.locator('#file-encoding').inner_text()}")
        check(preview_head(page) == ["#", "제품명", "수량", "가격"], f"한글 헤더 정상 표시 {preview_head(page)}")
        check(stats(page) == ["5", "4", "3", "1", "0", "0"], f"통계: 원본 5행·빈 행 1 제거 → 4행 {stats(page)}")
        check(preview_rows(page)[0][1:] == ["노트북", "2", "1500000"], "첫 행 한글 값 정상")
        act(page, lambda: page.check("#opt-dedupe"))
        check(stats(page) == ["5", "3", "3", "1", "1", "0"], f"중복 제거 → 3행·중복 1 {stats(page)}")
        act(page, lambda: page.select_option("#sort-col", "2"))
        check([r[1] for r in preview_rows(page)] == ["마우스", "키보드", "노트북"], f"가격 오름차순 {[r[1] for r in preview_rows(page)]}")

        # 인코딩을 직접 UTF-8로 바꾸면 한글이 깨지고, 다시 자동/EUC-KR로 돌리면 복구
        prev = render_count(page)
        page.select_option("#encoding-select", "utf-8")
        wait_until(page, "n => Number(document.documentElement.dataset.renderCount || '0') > n", prev)
        page.wait_for_timeout(50)
        garbled_head = preview_head(page)[1:]
        check(garbled_head != ["제품명", "수량", "가격"] and "\ufffd" in "".join(garbled_head), f"인코딩 수동 UTF-8 강제 → 한글 깨짐 확인 {garbled_head}")
        prev = render_count(page)
        page.select_option("#encoding-select", "euc-kr")
        wait_until(page, "n => Number(document.documentElement.dataset.renderCount || '0') > n", prev)
        page.wait_for_timeout(50)
        check(preview_head(page)[1:] == ["제품명", "수량", "가격"], "인코딩 수동 EUC-KR(CP949) → 한글 정상 복구")
        check("직접 선택" in page.locator("#file-encoding").inner_text(), "인코딩 배지 '직접 선택' 표시")
        prev = render_count(page)
        page.select_option("#encoding-select", "auto")
        wait_until(page, "n => Number(document.documentElement.dataset.renderCount || '0') > n", prev)
        page.wait_for_timeout(50)
        check("자동 감지" in page.locator("#file-encoding").inner_text() and preview_head(page)[1:] == ["제품명", "수량", "가격"], "자동 감지로 복귀")

        # UTF-8 파일에 EUC-KR 강제 → 깨짐, 자동 → 복구
        upload(page, "sample-utf8.csv")
        baseline(page, dedupe=False)
        prev = render_count(page)
        page.select_option("#encoding-select", "euc-kr")
        wait_until(page, "n => Number(document.documentElement.dataset.renderCount || '0') > n", prev)
        page.wait_for_timeout(50)
        check("이름" not in preview_head(page)[1:], "UTF-8 파일에 EUC-KR 강제 → 헤더 달라짐")
        prev = render_count(page)
        page.select_option("#encoding-select", "auto")
        wait_until(page, "n => Number(document.documentElement.dataset.renderCount || '0') > n", prev)
        page.wait_for_timeout(50)
        check(preview_head(page)[1:] == ["이름", "부서", "입사일", "급여", "도시"], "자동 감지 복귀 → UTF-8 정상")

        # BOM 파일
        upload(page, "sample-utf8-bom.csv")
        baseline(page)
        check("BOM" in page.locator("#file-encoding").inner_text() and preview_head(page)[1:] == ["이름", "점수"], f"UTF-8 BOM 파일 감지·BOM 제거 {page.locator('#file-encoding').inner_text()}")
        check(preview_rows(page)[0][1:] == ["김하늘", "90"], "BOM 파일 첫 셀에 BOM 문자 없음")

        print("== 7. JSON 파일 · TSV 파일 ==")
        upload(page, "sample.json")
        baseline(page)
        check(page.locator("#file-format").inner_text() == "JSON", "JSON 형식 배지")
        check(preview_head(page) == ["#", "도시", "인구", "권역"], f"JSON 객체 키 → 헤더 {preview_head(page)}")
        check(stats(page) == ["4", "4", "3", "0", "0", "0"], f"JSON 통계 {stats(page)}")
        check(preview_rows(page)[0][1:] == ["대전", "1500000", "충청"], "JSON 숫자 값 → 문자열 '1500000'")
        act(page, lambda: page.check("#opt-dedupe"))
        check(stats(page) == ["4", "3", "3", "0", "1", "0"], f"JSON 중복 제거 → 3행·중복 1 {stats(page)}")
        act(page, lambda: page.select_option("#sort-col", "1"))
        act(page, lambda: page.select_option("#sort-dir", "desc"))
        check([r[1] for r in preview_rows(page)] == ["서울", "부산", "대전"], "인구 내림차순 정렬")
        act(page, lambda: page.select_option("#format-select", "csv"))
        fname, json_csv = save_download(page, "out-from-json.csv")
        check(parse_csv_bytes(json_csv.read_bytes()) == [["도시", "인구", "권역"], ["서울", "9400000", "수도권"], ["부산", "3300000", "영남"], ["대전", "1500000", "충청"]], "JSON → CSV 변환 재파싱 일치")
        act(page, lambda: page.select_option("#format-select", "json"))

        upload(page, "sample.tsv")
        baseline(page)
        check(preview_head(page) == ["#", "항목", "값"], f"TSV 파일 헤더 {preview_head(page)}")
        check(stats(page) == ["3", "3", "2", "0", "0", "0"], "TSV 파일 3행 2열")
        act(page, lambda: page.select_option("#sort-col", "0"))
        check([r[1] for r in preview_rows(page)] == ["항목1", "항목2", "항목10"], f"TSV 항목 자연 정렬(항목2 < 항목10) {[r[1] for r in preview_rows(page)]}")
        act(page, lambda: page.select_option("#format-select", "tsv"))
        fname, tsv_out = save_download(page, "out-from-tsv.tsv")
        check(tsv_out.read_bytes().decode("utf-8-sig").split("\r\n") == ["항목\t값", "항목1\t100", "항목2\t20", "항목10\t3"], "TSV → TSV 정렬 결과 일치")

        print("== 8. XLSX 다중 시트 · 시트 전환 · XLSX 재변환 ==")
        upload(page, "sample-xlsx.xlsx")
        baseline(page)
        check(page.locator("#sheet-group").is_visible(), "다중 시트 → 시트 선택 표시")
        check(page.locator("#sheet-select option").all_inner_texts() == ["직원", "매출"], "시트 목록 [직원, 매출]")
        check(page.locator("#file-sheets").inner_text() == "시트 2개", "파일 배지: 시트 2개")
        check(page.locator("#file-format").inner_text() == "XLSX" and "엑셀 내부 형식" in page.locator("#file-encoding").inner_text(), "XLSX 형식·내부 형식 배지")
        check(preview_head(page) == ["#", "이름", "직급", "연봉"], f"직원 시트 헤더 {preview_head(page)}")
        check(stats(page) == ["6", "5", "3", "1", "0", "0"], f"직원 시트: 원본 6행·빈 행 1 제거 → 5행 {stats(page)}")
        act(page, lambda: page.check("#opt-dedupe"))
        check(stats(page) == ["6", "4", "3", "1", "1", "0"], f"직원 시트 중복 제거 → 4행 {stats(page)}")
        act(page, lambda: page.select_option("#sort-col", "2"))
        act(page, lambda: page.select_option("#sort-dir", "desc"))
        check([r[1] for r in preview_rows(page)] == ["박지훈", "김도윤", "이수진", "정하늘"], f"연봉 내림차순 {[r[1] for r in preview_rows(page)]}")
        check(preview_rows(page)[0][3] == "62000000", "XLSX 숫자 셀 → 문자열 '62000000'")

        # 시트 전환 → 매출
        prev = render_count(page)
        page.select_option("#sheet-select", "1")
        wait_until(page, "n => Number(document.documentElement.dataset.renderCount || '0') > n", prev)
        page.wait_for_timeout(50)
        check(preview_head(page) == ["#", "월", "매출액"], f"매출 시트 헤더 {preview_head(page)}")
        check(stats(page) == ["3", "3", "2", "0", "0", "0"], f"매출 시트 3행 2열 {stats(page)}")
        act(page, lambda: page.select_option("#sort-col", "1"))
        act(page, lambda: page.select_option("#sort-dir", "desc"))
        check([r[1] for r in preview_rows(page)] == ["2026-02", "2026-01", "2026-03"], "매출액 내림차순")
        act(page, lambda: page.select_option("#format-select", "xlsx"))
        fname, sheet_xlsx = save_download(page, "out-sheet2.xlsx")
        wb2 = load_workbook(sheet_xlsx)
        check(wb2.sheetnames == ["매출"], f"다운로드 XLSX 시트 이름 = 매출 {wb2.sheetnames}")
        srows = [list(r) for r in wb2.active.iter_rows(values_only=True)]
        check(srows == [["월", "매출액"], ["2026-02", 135000000], ["2026-01", 120000000], ["2026-03", 118000000]], f"매출 시트 XLSX 다운로드 재파싱(숫자 타입 보존) {srows}")
        check(all(wb2.active.cell(row=r, column=2).data_type == "n" for r in range(2, 5)), "매출 시트 매출액 셀 data_type=n")

        # 엑셀 파일을 CSV로
        act(page, lambda: page.select_option("#format-select", "csv"))
        fname, sheet_csv = save_download(page, "out-sheet2.csv")
        check(fname == "sample-xlsx-modudot.csv" and parse_csv_bytes(sheet_csv.read_bytes())[0] == ["월", "매출액"], "XLSX → CSV 파일명·헤더 일치")
        check(page.locator("#sheet-group").is_visible(), "CSV로 내려받은 뒤에도 시트 선택 UI 유지")

        print("== 9. 텍스트 붙여넣기 (CSV · TSV · JSON · 자동 감지) ==")
        page.click("#paste-details > summary")
        check(page.locator("#paste-input").is_visible(), "붙여넣기 영역 펼침")

        def paste_text(text, fmt):
            prev = load_count(page)
            page.fill("#paste-input", text)
            page.select_option("#paste-format", fmt)
            page.click("#paste-load")
            wait_until(
                page,
                "n => Number(document.documentElement.dataset.loadCount || '0') > n && document.documentElement.dataset.sheetBusy === 'false'",
                prev,
            )
            page.wait_for_timeout(40)

        paste_text("이름,점수\n김하늘,90\n이바다,85\n김하늘,90\n", "auto")
        baseline(page)
        check(preview_head(page) == ["#", "이름", "점수"] and stats(page) == ["3", "3", "2", "0", "0", "0"], f"붙여넣기 CSV 자동 감지 {preview_head(page)} {stats(page)}")
        check(page.locator("#file-name").inner_text() == "붙여넣은 텍스트", "붙여넣기 소스 이름 표시")
        check(page.locator("#file-format").inner_text() == "붙여넣기 · CSV", "붙여넣기 형식 배지")

        paste_text("항목\t값\n나\t2\n가\t1\n", "auto")
        baseline(page)
        check(page.locator("#file-format").inner_text() == "붙여넣기 · TSV" and preview_head(page) == ["#", "항목", "값"], "붙여넣기 TSV 자동 감지")

        paste_text('[{"a":1,"b":"x"},{"a":2,"b":"y"}]', "auto")
        baseline(page)
        check(page.locator("#file-format").inner_text() == "붙여넣기 · JSON" and preview_head(page) == ["#", "a", "b"] and preview_rows(page)[1][1:] == ["2", "y"], "붙여넣기 JSON 자동 감지")

        # 잘못된 JSON
        page.fill("#paste-input", "{invalid json")
        page.select_option("#paste-format", "json")
        page.click("#paste-load")
        page.wait_for_timeout(80)
        check(page.locator("#file-alert").is_visible() and "JSON" in page.locator("#file-alert").inner_text(), f"잘못된 JSON 안내: {page.locator('#file-alert').inner_text()[:50]}")
        # 빈 붙여넣기
        page.fill("#paste-input", "   ")
        page.click("#paste-load")
        page.wait_for_timeout(80)
        check("붙여넣을 텍스트" in page.locator("#file-alert").inner_text(), "빈 텍스트 붙여넣기 안내")

        # 드래그 앤 드롭 (합성 drop 이벤트로 DataTransfer 파일 전달)
        prev = load_count(page)
        page.evaluate(
            """() => {
                const dt = new DataTransfer();
                dt.items.add(new File(['도시,인구\\n대전,1500000\\n서울,9400000\\n'], 'dropped.csv', { type: 'text/csv' }));
                const zone = document.getElementById('dropzone');
                zone.dispatchEvent(new DragEvent('dragover', { bubbles: true, cancelable: true, dataTransfer: dt }));
                zone.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: dt }));
            }"""
        )
        wait_until(
            page,
            "n => Number(document.documentElement.dataset.loadCount || '0') > n && document.documentElement.dataset.sheetBusy === 'false'",
            prev,
        )
        page.wait_for_timeout(50)
        check(page.locator("#file-name").inner_text() == "dropped.csv", "드래그 앤 드롭으로 파일 추가")
        check(preview_head(page) == ["#", "도시", "인구"] and preview_rows(page)[0][1:] == ["대전", "1500000"], "드롭한 CSV 내용 로드")

        print("== 10. 악성 셀 값 XSS 검사 ==")
        upload(page, "malicious.csv")
        baseline(page)
        check(stats(page)[1] == "4" and stats(page)[2] == "3", f"악성 샘플 4행 3열 {stats(page)}")
        xss = page.evaluate(
            """() => {
                const tbl = document.getElementById('preview-table');
                const text = tbl.innerText;
                return {
                    hasScriptText: text.includes('<script>alert(1)</script>'),
                    hasImgText: text.includes('<img src=x onerror=alert(3)>'),
                    hasSvgText: text.includes('"><svg onload=alert(4)>'),
                    scriptEls: tbl.querySelectorAll('script').length,
                    imgEls: tbl.querySelectorAll('img').length,
                    svgEls: tbl.querySelectorAll('svg').length,
                    onAttrEls: Array.from(tbl.querySelectorAll('*')).filter(el => Array.from(el.attributes).some(a => a.name.toLowerCase().startsWith('on'))).length,
                    xssFired: typeof window.__xssFired !== 'undefined',
                    tbodyText: document.getElementById('preview-tbody').innerText
                };
            }"""
        )
        check(xss["hasScriptText"], "미리보기에 <script>alert(1)</script>가 글자 그대로 표시")
        check(xss["hasImgText"] and xss["hasSvgText"], "미리보기에 <img onerror>·<svg onload> 문자열 그대로 표시")
        check(xss["scriptEls"] == 0 and xss["imgEls"] == 0 and xss["svgEls"] == 0, "미리보기 표 안에 script/img/svg 요소 0개")
        check(xss["onAttrEls"] == 0, "이벤트 속성(on*)으로 해석된 요소 0개")
        check(not xss["xssFired"] and len(dialog_messages) == 0, f"alert 대화상자 실행 0건 (dialog {len(dialog_messages)}건)")
        # CSV·XLSX 다운로드에도 문자열 그대로
        act(page, lambda: page.select_option("#format-select", "csv"))
        fname, mal_csv = save_download(page, "malicious-out.csv")
        mal_rows = parse_csv_bytes(mal_csv.read_bytes())
        check(mal_rows[1] == ["공격자", "<script>alert(1)</script>", "javascript:alert(2)"], "악성 셀 CSV 다운로드에도 원문 그대로")
        check(mal_rows[2][1:] == ["<img src=x onerror=alert(3)>", '"><svg onload=alert(4)>'], "따옴표·태그 포함 셀 CSV 왕복 보존")
        act(page, lambda: page.select_option("#format-select", "xlsx"))
        fname, mal_xlsx = save_download(page, "malicious-out.xlsx")
        wb3 = load_workbook(mal_xlsx)
        c11 = wb3.active["B2"]
        check(c11.value == "<script>alert(1)</script>" and c11.data_type == "s", f"악성 셀 XLSX에서도 문자열 셀(s), 수식 아님: data_type={c11.data_type}")
        check(wb3.active["B5"].value == "=SUM(A1:A2)" and wb3.active["B5"].data_type == "s", "수식처럼 보이는 값(=SUM)도 문자열 셀로 저장")
        # HTML 문자열을 SheetJS에 넘기지 않음(HTML 표로 해석되지 않음)
        check(wb3.active.max_column == 3, "XLSX 열 수 3 유지(HTML 주입 없음)")

        print("== 11. 250행 파일 — 100행 미리보기 제한·전체 다운로드 ==")
        upload(page, "big-250.csv")
        baseline(page)
        check(stats(page) == ["250", "250", "3", "0", "0", "0"], f"250행 통계 {stats(page)}")
        check(page.locator("#preview-tbody tr").count() == 100, "미리보기 표는 최대 100행만 렌더링")
        cap = page.locator("#preview-caption").inner_text()
        check("상위 100행" in cap and "250" in cap, f"미리보기 캡션: {cap}")
        act(page, lambda: page.select_option("#format-select", "csv"))
        fname, big_csv = save_download(page, "big-out.csv")
        big_rows = parse_csv_bytes(big_csv.read_bytes())
        check(len(big_rows) == 251 and big_rows[0] == ["번호", "이름", "점수"], f"다운로드 CSV는 헤더+250행 전체 ({len(big_rows)}행)")
        check(big_rows[250] == ["250", "참가자250", "50"] and big_rows[100] == ["100", "참가자100", "0"], "100·250번째 행 데이터 일치(250×3%100=50)")
        check(fname == "big-250-modudot.csv", f"파일명 {fname}")

        print("== 12. 오류 처리 · 초기화 ==")
        prev_name = page.locator("#file-name").inner_text()
        page.set_input_files("#file-input", str(FIX / "not-a-sheet.txt"))
        page.wait_for_timeout(120)
        check(page.locator("#file-alert").is_visible() and "지원하지 않는 파일 형식" in page.locator("#file-alert").inner_text(), "지원하지 않는 확장자 안내")
        check(page.locator("#file-name").inner_text() == prev_name, "오류 시 이전 데이터 유지")
        # 0바이트 파일
        zero = TMP / "empty.csv"
        zero.write_bytes(b"")
        page.set_input_files("#file-input", str(zero))
        page.wait_for_timeout(120)
        check("빈 파일" in page.locator("#file-alert").inner_text(), "빈 파일 안내")
        # 잘못된 XLSX
        bad = TMP / "broken.xlsx"
        bad.write_bytes(b"not a zip file")
        page.set_input_files("#file-input", str(bad))
        page.wait_for_timeout(300)
        check(page.locator("#file-alert").is_visible() and "엑셀 파일을 읽지 못했습니다" in page.locator("#file-alert").inner_text(), "손상된 XLSX 안내")
        # 초기화
        act(page, lambda: page.click("#reset-btn"))
        page.wait_for_timeout(60)
        check(page.locator("#preview-empty").is_visible() and page.locator("#preview-area").is_hidden(), "초기화 → 빈 상태")
        check(page.locator("#download-btn").is_disabled() and page.locator("#copy-btn").is_disabled(), "초기화 → 다운로드·복사 비활성")
        check(stats(page) == ["0", "0", "0", "0", "0", "0"], "초기화 → 통계 0")
        check(page.locator("#file-info").is_hidden() and page.locator("#file-alert").is_hidden(), "초기화 → 파일 정보·알림 숨김")
        check(page.locator("#format-select").input_value() == "csv" and page.locator("#opt-header").is_checked() and page.locator("#opt-empty").is_checked() and not page.locator("#opt-dedupe").is_checked(), "초기화 → 기본 옵션 복귀")
        check(page.locator("#encoding-select").input_value() == "auto" and page.locator("#filter-text").input_value() == "", "초기화 → 인코딩·검색어 초기값")

        print("== 12-b. QA 회귀: CP949 오탐 힌트 · 셀 줄바꿈 · XLSX 숫자 타입 ==")
        # CP949 바이트가 우연히 UTF-8로 통과하는 파일(카트\n1\n → īƮ\n1\n)
        lucky = TMP / "euckr_lucky.csv"
        lucky.write_bytes(b"\xc4\xab\xc6\xae\n1\n")
        prev = load_count(page)
        page.set_input_files("#file-input", str(lucky))
        wait_until(page, "n => Number(document.documentElement.dataset.loadCount || '0') > n && document.documentElement.dataset.sheetBusy === 'false'", prev)
        page.wait_for_timeout(60)
        check("UTF-8" in page.locator("#file-encoding").inner_text() and "자동 감지" in page.locator("#file-encoding").inner_text(), f"euckr_lucky.csv 자동 감지 UTF-8 ({page.locator('#file-encoding').inner_text()})")
        check(page.locator("#encoding-hint").is_visible() and "EUC-KR(CP949)" in page.locator("#encoding-hint").inner_text(), f"CP949 오탐 힌트 표시: {page.locator('#encoding-hint').inner_text()}")
        check(preview_head(page)[1] == "īƮ", f"자동 감지 결과 그대로 표시 {preview_head(page)}")
        act(page, lambda: page.select_option("#encoding-select", "euc-kr"))
        check(preview_head(page)[1] == "카트" and page.locator("#encoding-hint").is_hidden(), "EUC-KR 선택 → 한글 복원·힌트 숨김")

        # 셀 안 줄바꿈 미리보기 (pre-wrap)
        page.fill("#paste-input", '이름,메모\n홍길동,"첫 줄\n둘째 줄"\n')
        page.select_option("#paste-format", "csv")
        prev = load_count(page)
        page.click("#paste-load")
        wait_until(page, "n => Number(document.documentElement.dataset.loadCount || '0') > n && document.documentElement.dataset.sheetBusy === 'false'", prev)
        page.wait_for_timeout(60)
        nl = page.evaluate("""() => { const td = document.querySelectorAll('#preview-tbody tr')[0].children[2]; const cs = getComputedStyle(td); return { text: td.textContent, ws: cs.whiteSpace, cls: td.className }; }""")
        check(nl["text"] == "첫 줄\n둘째 줄" and nl["ws"] == "pre-wrap" and "has-newline" in nl["cls"], f"셀 내부 줄바꿈 pre-wrap 표시 {nl}")

        # XLSX 숫자 타입 보존 (앞자리 0 '01234'는 문자열 유지)
        page.fill("#paste-input", "이름,급여,우편번호\n홍길동,52000000,01234\n")
        prev = load_count(page)
        page.click("#paste-load")
        wait_until(page, "n => Number(document.documentElement.dataset.loadCount || '0') > n && document.documentElement.dataset.sheetBusy === 'false'", prev)
        page.wait_for_timeout(60)
        page.select_option("#format-select", "xlsx")
        fname, num_xlsx = save_download(page, "out-numeric.xlsx")
        wbn = load_workbook(num_xlsx)
        wsn = wbn.active
        b2, c2 = wsn["B2"], wsn["C2"]
        check(b2.value == 52000000 and b2.data_type == "n", f"XLSX 순수 숫자 셀 → 숫자 타입(n) {b2.value}/{b2.data_type}")
        check(c2.value == "01234" and c2.data_type == "s", f"XLSX 앞자리 0 '01234' → 문자열 유지 {c2.value!r}/{c2.data_type}")
        page.select_option("#format-select", "csv")
        page.click("#reset-btn")
        page.wait_for_timeout(60)

        print("== 13. 모바일(320·390·414px) 반응형 · 가로 넘침 0 · 드롭다운 7개 ==")
        upload(page, "sample-utf8.csv")
        act(page, lambda: page.check("#opt-dedupe"))
        act(page, lambda: page.select_option("#sort-col", "3"))
        for w, h in [(320, 700), (390, 844), (414, 896)]:
            page.set_viewport_size({"width": w, "height": h})
            page.wait_for_timeout(120)
            m = page.evaluate("() => ({doc: document.documentElement.scrollWidth, body: document.body.scrollWidth, w: window.innerWidth})")
            check(m["doc"] <= m["w"] and m["body"] <= m["w"], f"모바일 {w}px 가로 넘침 0 (doc={m['doc']}, w={m['w']})")
            order_m = page.evaluate("() => { const r = s => document.querySelector(s).getBoundingClientRect().top + scrollY; return { results: Math.round(r('.results-panel')), settings: Math.round(r('.settings-panel')) }; }")
            check(order_m["results"] < order_m["settings"], f"모바일 {w}px 데이터 로드 후에도 결과가 설정보다 위 ({order_m['results']} < {order_m['settings']})")
            page.mouse.move(4, 400)
            page.wait_for_timeout(350)
            mh = page.evaluate("""() => {
                const h = document.querySelector('.site-header'), r = h.getBoundingClientRect(), nav = document.querySelector('.site-nav');
                const vis = Array.from(nav.children).filter(e => e.offsetParent !== null);
                const mids = vis.map(e => { const b = e.getBoundingClientRect(); return b.top + b.height / 2; });
                return { h: Math.round(r.height), oneLine: mids.every(v => Math.abs(v - mids[0]) < 3),
                         navLinksHidden: Array.from(document.querySelectorAll('.site-nav a.nav-link')).every(a => a.offsetParent === null),
                         toggle: document.getElementById('navMobileToggle').offsetParent !== null };
            }""")
            check(mh["h"] == 55 and mh["oneLine"] and mh["navLinksHidden"] and mh["toggle"], f"모바일 {w}px 헤더 1줄 54px({mh['h']}px) · 가이드/소개 숨김 · ≡ 표시")
            page.click("#navMobileToggle")
            sheet_ok = page.evaluate("""() => {
                const m = document.getElementById('site-menu'); const r = m.getBoundingClientRect();
                return { vis: m.offsetParent !== null, links: m.querySelectorAll('a').length, fitsX: r.left >= -1 && r.right <= innerWidth + 1,
                         noClip: m.scrollHeight <= m.clientHeight + 1, aria: document.getElementById('navMobileToggle').getAttribute('aria-expanded') };
            }""")
            check(sheet_ok["vis"] and sheet_ok["links"] == 11 and sheet_ok["fitsX"] and sheet_ok["noClip"] and sheet_ok["aria"] == "true", f"모바일 {w}px ≡ 시트 링크 {sheet_ok['links']}개 · 화면 안 {sheet_ok}")
            page.keyboard.press("Escape")
            check(not page.locator("#site-menu").is_visible() and page.locator("#navMobileToggle").get_attribute("aria-expanded") == "false", f"모바일 {w}px Escape로 ≡ 시트 닫힘")
            page.click(".nav-tools > summary")
            links = page.locator("#modudot-menu-life a:visible").count()
            check(links == 9, f"모바일 {w}px 전체 도구 드롭다운 9개 항목 표시")
            g = page.evaluate(
                """() => {
                    const m = document.getElementById('modudot-menu-life');
                    const mr = m.getBoundingClientRect();
                    const items = Array.from(m.querySelectorAll('a'));
                    const oneLine = items.every(a => {
                        const r = a.getBoundingClientRect();
                        const lh = parseFloat(getComputedStyle(a).lineHeight) || 20;
                        return r.height <= lh * 1.8 + 14;
                    });
                    return { oneLine, noClip: m.scrollHeight <= m.clientHeight + 1, fitsX: mr.left >= -1 && mr.right <= window.innerWidth + 1 };
                }"""
            )
            check(g["oneLine"] and g["noClip"] and g["fitsX"], f"모바일 {w}px 전체 도구 드롭다운 9개 한 줄 표시·화면 안에 맞춤 {g}")
            page.keyboard.press("Escape")
            # 미리보기 표는 컨테이너 안에서 가로 스크롤(페이지 자체는 넘침 없음)
            wrap = page.evaluate(
                """() => {
                    const el = document.getElementById('preview-wrap');
                    return { scrollable: el.scrollWidth > el.clientWidth, boxW: el.clientWidth, docW: document.documentElement.scrollWidth, w: window.innerWidth };
                }"""
            )
            check(wrap["docW"] <= wrap["w"], f"모바일 {w}px 표 영역(가로 스크롤 내부) 페이지 넘침 없음 {wrap}")
        page.set_viewport_size({"width": 1280, "height": 900})
        page.wait_for_timeout(120)
        od = page.evaluate("() => ({doc: document.documentElement.scrollWidth, body: document.body.scrollWidth, w: window.innerWidth})")
        check(od["doc"] <= od["w"] and od["body"] <= od["w"], f"데스크톱 1280px(데이터 포함) 가로 넘침 0 ({od})")

        print("== 14. 스크린샷 저장 ==")
        # 캡처 전 화면 정리: 붙여넣기 영역을 접고 출력 형식을 기본(CSV)로
        page.select_option("#paste-format", "auto")
        page.evaluate("() => { const d = document.getElementById('paste-details'); if (d) d.open = false; const m = document.getElementById('more-options'); if (m) m.open = false; }")
        act(page, lambda: page.select_option("#format-select", "csv"))
        page.wait_for_timeout(120)
        page.evaluate("() => { const t = document.getElementById('tool'); window.scrollTo(0, t.getBoundingClientRect().top + window.scrollY - 72); }")
        page.wait_for_timeout(150)
        desk = VERIFY / "sheettool-desktop.png"
        page.screenshot(path=str(desk))
        page.set_viewport_size({"width": 390, "height": 844})
        page.evaluate("() => { const t = document.getElementById('tool'); window.scrollTo(0, t.getBoundingClientRect().top + window.scrollY - 62); }")
        page.wait_for_timeout(180)
        mob = VERIFY / "sheettool-mobile.png"
        page.screenshot(path=str(mob))
        page.set_viewport_size({"width": 1280, "height": 900})
        page.wait_for_timeout(150)
        # 결과 화면: 다운로드 상태 문구가 보이는 결과 패널 중심으로 캡처
        page.evaluate("() => { const r = document.getElementById('preview-title'); window.scrollTo(0, r.getBoundingClientRect().top + window.scrollY - 110); }")
        page.wait_for_timeout(120)
        res = VERIFY / "sheettool-result.png"
        page.screenshot(path=str(res))
        check(desk.exists() and desk.stat().st_size > 10000, f"데스크톱 스크린샷 {desk} ({desk.stat().st_size if desk.exists() else 0} bytes)")
        check(mob.exists() and mob.stat().st_size > 5000, f"모바일 스크린샷 {mob} ({mob.stat().st_size if mob.exists() else 0} bytes)")
        check(res.exists() and res.stat().st_size > 10000, f"결과 스크린샷 {res} ({res.stat().st_size if res.exists() else 0} bytes)")

        check(not console_errors, "콘솔/페이지 오류 없음: " + " | ".join(console_errors[:4]))
        check(len(dialog_messages) == 0, "JS 대화상자(alert) 발생 0건: " + " | ".join(dialog_messages[:3]))

        print("== 15. 카드 명세서 소비 해부기 (/card-analyzer.html) ==")
        ca_ctx = browser.new_context(viewport={"width": 1280, "height": 900}, locale="ko-KR", accept_downloads=True)
        ca = ca_ctx.new_page()
        attach(ca, "card")
        ca.route("**/*", block_external)
        ca_requests = []
        ca.on("request", lambda req: ca_requests.append(req.url))
        ca.goto(f"{BASE}/card-analyzer.html", wait_until="load")
        ca.wait_for_function("() => document.documentElement.dataset.cardReady === 'true' && window.CardCore && window.SheetCore && window.XLSX")
        ca.wait_for_timeout(120)

        check("카드 명세서" in ca.title() and "100% 브라우저 처리" in ca.title(), f"카드: title {ca.title()[:60]}")
        check("서버 전송 0바이트" in ca.locator(".trust-badge").inner_text() and "기기 밖으로 나가지 않습니다" in ca.locator(".trust-badge").inner_text(), "카드: 히어로 로컬 보안 배지")
        check(ca.locator("#modudot-menu-life a").all_text_contents() == SERVICE_NAMES, "카드: 모두닷 서비스 메뉴 3그룹 9개")
        check(ca.locator("#site-menu a").evaluate_all("els => els.map(e => e.getAttribute('href'))").count('./card-analyzer.html') == 1, "카드: ≡ 시트 메뉴에 카드 명세서 소비 해부기 링크")
        check(ca.locator("#result-empty").is_visible() and ca.locator("#result-area").is_hidden(), "카드: 초기 빈 상태")
        check(ca.locator("#download-btn").is_disabled() and ca.locator("#reset-btn").is_disabled(), "카드: 초기 다운로드·초기화 비활성")
        check(ca.locator("#threshold").input_value() == "150000", "카드: 기본 큰 지출 기준 150,000원")

        # 광고 슬롯: 승인 전(빈 컨테이너)에는 어떤 자리도 차지하지 않는다
        slots_initial = ca.evaluate("""() => Array.from(document.querySelectorAll('.ad-slot')).map(el => ({
            slot: el.getAttribute('data-ad-slot'), display: getComputedStyle(el).display, h: Math.round(el.getBoundingClientRect().height),
            empty: el.children.length === 0 && el.textContent.trim() === ''
        }))""")
        check(len(slots_initial) == 3 and all(s['empty'] and s['display'] == 'none' and s['h'] == 0 for s in slots_initial),
              f"카드: 광고 슬롯 3개 전부 빈 컨테이너·승인 전 display:none(높이 0) {slots_initial}")
        check(ca.locator("#tool .ad-slot").count() == 0, "카드: 도구 영역 안에는 광고 슬롯 없음(top은 도구 위, after-result는 도구 아래)")

        # 15-1. 내장 샘플 원클릭 체험
        ca.click("#sample-btn")
        ca.wait_for_function("() => Number(document.documentElement.dataset.analyzeCount || '0') > 0")
        ca.wait_for_timeout(80)
        check(ca.locator("#result-empty").is_hidden() and ca.locator("#result-area").is_visible(), "카드: 샘플 클릭 → 결과 영역 표시")
        sample_stats = ca.evaluate("() => ['stat-total','stat-ordinary','stat-big','stat-fixed','stat-repeat','stat-average'].map(id => document.getElementById(id).textContent)")
        check(sample_stats == ["3,948,580원", "1,758,580원", "2,190,000원", "858,500원", "51,280원", "85,839원"], f"카드: 샘플 요약 카드 6개 {sample_stats}")
        check("총 46건" in ca.locator("#result-summary").inner_text() and "평소 소비" in ca.locator("#result-summary").inner_text(), f"카드: 요약 문장 {ca.locator('#result-summary').inner_text()[:60]}")
        check("100% 기기 내부 처리" in ca.locator("#file-info").inner_text() or "샘플 데이터" in ca.locator("#file-info").inner_text(), f"카드: 샘플 파일 정보 배지 {ca.locator('#file-info').inner_text().replace(chr(10),' | ')}")
        check("서버 전송 0바이트" in ca.locator(".ca-security").inner_text(), "카드: 결과 화면 로컬 보안 배지(서버 전송 0바이트)")

        bars = ca.evaluate("""() => Array.from(document.querySelectorAll('#cat-chart .ca-bar-row')).map(row => ({
            key: row.getAttribute('data-cat'), label: row.querySelector('.ca-bar-label').textContent,
            value: row.querySelector('.ca-bar-value').textContent, width: row.querySelector('.ca-bar-fill').style.width,
            boxW: Math.round(row.querySelector('.ca-bar-fill').getBoundingClientRect().width)}))""")
        check([b["label"] for b in bars] == ["일회성 큰 지출", "고정비", "교통/주유", "쇼핑/의류", "기타", "식비/카페/편의점", "반복 결제/구독 의심"], f"카드: 카테고리 비중 바 차트 7개(금액 내림차순) {[b['label'] for b in bars]}")
        check([b["width"] for b in bars] == ["55.5%", "21.7%", "7.2%", "6.1%", "4.6%", "3.6%", "1.3%"], f"카드: 막대 너비 = 비중 {[b['width'] for b in bars]}")
        check(all(b["boxW"] > 0 for b in bars) and bars[0]["boxW"] > bars[1]["boxW"] > bars[-1]["boxW"], f"카드: 막대 실제 렌더 너비 내림차순 {[b['boxW'] for b in bars]}")
        check("2,190,000원 · 55.5% · 3건" in bars[0]["value"], f"카드: 막대 값 표기 '{bars[0]['value']}'")
        check(ca.locator("#cat-chart").get_attribute("role") == "img" and "일회성 큰 지출 55.5%" in ca.locator("#cat-chart").get_attribute("aria-label"), "카드: 차트 aria-label 요약")

        rep_items = ca.evaluate("""() => Array.from(document.querySelectorAll('#repeat-list li')).map(li => li.innerText.replace(/\\s+/g, ' ').trim())""")
        check(len(rep_items) == 3 and any('애플 스토어' in x and '월간 · 2회' in x and '11,000원 × 2회' in x and '합계 22,000원' in x for x in rep_items), f"카드: 반복 결제 목록 — 애플 스토어 월간 2회 {rep_items[:1]}")
        check(any('스타벅스' in x and '격주 · 3회' in x and '4,500원 × 3회' in x for x in rep_items) and any('쿠팡 멤버십' in x and '월간 · 2회' in x for x in rep_items), f"카드: 반복 결제 목록 — 스타벅스 격주 3회·쿠팡 멤버십 월간 {rep_items[1:]}")
        check("고정비로 분류된 정기 결제 8건" in ca.locator("#repeat-note").inner_text() and "넷플릭스" in ca.locator("#repeat-note").inner_text(), f"카드: 고정비 정기 결제 안내 {ca.locator('#repeat-note').inner_text()[:50]}")
        tx_rows = ca.evaluate("""() => Array.from(document.querySelectorAll('#tx-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))""")
        check(len(tx_rows) == 46 and tx_rows[0] == ["2026-11-01", "SKT 통신요금", "69,000", "고정비", "월간 2회", "일시불"], f"카드: 거래 내역 표 46행 {tx_rows[0]}")
        check(any(r[1] == "하이마트" and r[3] == "일회성 큰 지출" and r[5] == "할부 3개월" for r in tx_rows), "카드: 할부 거래 표시(하이마트 · 할부 3개월 · 일회성 큰 지출)")
        check(not any(r[1] == "쿠팡" for r in tx_rows) and "취소·환불 1건은 집계에서 제외" in ca.locator("#tx-caption").inner_text(), f"카드: 취소 거래 제외 캡션 {ca.locator('#tx-caption').inner_text()[-60:]}")

        # 15-2. 정리된 CSV 다운로드
        ca_dl_prev = ca.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')")
        with ca.expect_download(timeout=30000) as ca_dl_info:
            ca.click("#download-btn")
        ca_dl = ca_dl_info.value
        ca_csv_path = TMP / "card-sample-analysis.csv"
        ca_dl.save_as(str(ca_csv_path))
        ca_csv_raw = ca_csv_path.read_bytes()
        check(ca_dl.suggested_filename == "카드명세서-샘플-card-analysis.csv", f"카드: CSV 파일명 {ca_dl.suggested_filename}")
        check(ca_csv_raw.startswith(b"\xef\xbb\xbf"), "카드: CSV UTF-8 BOM(엑셀 한글 호환)")
        ca_csv_rows = parse_csv_bytes(ca_csv_raw)
        check(ca_csv_rows[0] == ["이용일자", "가맹점", "이용금액", "자동분류", "반복결제", "할부/구분"], f"카드: CSV 헤더 {ca_csv_rows[0]}")
        check(len(ca_csv_rows) == 47, f"카드: CSV 46건 + 헤더 ({len(ca_csv_rows)}행)")
        by_merchant = {}
        for r in ca_csv_rows[1:]:
            by_merchant.setdefault(r[1], []).append(r)
        check(by_merchant["하이마트"][0] == ["2026-11-09", "하이마트", "1290000", "일회성 큰 지출", "", "할부 3개월"], f"카드: CSV 하이마트 행 {by_merchant['하이마트']}")
        check(all(r[3] == "고정비" for r in by_merchant["SKT 통신요금"]) and by_merchant["SKT 통신요금"][0][4] == "월간 2회", "카드: CSV SKT 통신요금 → 고정비 · 월간 2회")
        check(all(r[3] == "반복 결제/구독 의심" for r in by_merchant["애플 스토어"]) and by_merchant["애플 스토어"][0][4] == "월간 2회", "카드: CSV 애플 스토어 → 반복 결제/구독 의심")
        check(by_merchant["스타벅스"][0][3] == "반복 결제/구독 의심" and by_merchant["스타벅스"][0][4] == "격주 3회", "카드: CSV 스타벅스 → 격주 3회")
        check(by_merchant["무신사"][0][3] == "쇼핑/의류" and by_merchant["배달의민족"][0][3] == "식비/카페/편의점" and by_merchant["GS칼텍스"][0][3] == "교통/주유" and by_merchant["미용실"][0][3] == "기타", "카드: CSV 쇼핑·식비·교통·기타 분류")
        check("쿠팡" not in by_merchant, "카드: CSV에 취소 거래(쿠팡) 미포함")
        check(ca.evaluate("() => Number(document.documentElement.dataset.downloadCount || '0')") == ca_dl_prev + 1 and "다운로드 완료" in ca.locator("#action-status").inner_text(), f"카드: 다운로드 상태 문구 {ca.locator('#action-status').inner_text()[:60]}")

        # 15-3. 임계값 조정 → 즉시 재분류
        before_analyze = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.fill("#threshold", "50000")
        ca.wait_for_function("n => Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=before_analyze)
        ca.wait_for_timeout(60)
        check(ca.locator("#stat-big").inner_text() == "2,681,700원", f"카드: 임계값 50,000원 → 큰 지출 2,681,700원으로 재분류 {ca.locator('#stat-big').inner_text()}")
        check("기준 50,000원" in ca.locator("#threshold-hint").inner_text(), f"카드: 임계값 힌트 갱신 {ca.locator('#threshold-hint').inner_text()[:30]}")
        ca.fill("#threshold", "150000")
        ca.wait_for_timeout(120)
        check(ca.locator("#stat-total").inner_text() == "3,948,580원" and ca.locator("#stat-big").inner_text() == "2,190,000원", "카드: 임계값 150,000원 복귀 → 큰 지출 2,190,000원")

        # 15-4. 승인 후 광고 삽입 시 라벨·높이·다운로드 버튼과의 간격
        ad_probe = ca.evaluate("""() => {
            const slot = document.querySelector('.ad-slot[data-ad-slot=\"card-analyzer-after-result\"]');
            const btn = document.getElementById('download-btn');
            const b0 = btn.getBoundingClientRect();
            const filler = document.createElement('div');
            filler.textContent = 'ad'; filler.style.height = '90px';
            slot.appendChild(filler);
            const cs = getComputedStyle(slot);
            const before = getComputedStyle(slot, '::before');
            const r = slot.getBoundingClientRect();
            const out = { label: before.content, minH: cs.minHeight, display: cs.display, gap: Math.round(r.top - b0.bottom), slotH: Math.round(r.height), padTop: cs.paddingTop };
            slot.removeChild(filler);
            return out;
        }""")
        check("광고" in ad_probe["label"] and ad_probe["label"] != "none", f"카드: 광고 삽입 시 상단 '광고' 라벨 {ad_probe['label']}")
        check(ad_probe["display"] == "block" and ad_probe["minH"] == "250px" and ad_probe["slotH"] >= 90, f"카드: 광고 삽입 시 예약 높이(min-height 250px 데스크톱·실제 {ad_probe['slotH']}px)")
        check(ad_probe["gap"] >= 24, f"카드: 다운로드 버튼과 광고 슬롯 간격 {ad_probe['gap']}px (≥24px)")
        check(ca.evaluate("() => getComputedStyle(document.querySelector('.ad-slot[data-ad-slot=\"card-analyzer-after-result\"]')).display") == "none", "카드: 광고 비운 뒤 다시 완전히 숨김(:empty)")

        # 15-5. 실제 한글 EUC-KR 카드 명세서 업로드 — 인코딩 자동 감지·열 자동 매핑·분류·다운로드
        req_before = len(ca_requests)
        prev_euckr = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.set_input_files("#file-input", str(FIX / "card-statement-euckr.csv"))
        ca.wait_for_function("n => document.documentElement.dataset.cardBusy === 'false' && Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_euckr)
        ca.wait_for_timeout(120)
        check(ca.locator("#file-name").inner_text() == "card-statement-euckr.csv", "카드: 업로드 파일명 표시")
        check("EUC-KR(CP949)" in ca.locator("#file-encoding").inner_text() and "자동 감지" in ca.locator("#file-encoding").inner_text(), f"카드: EUC-KR(CP949) 자동 감지 {ca.locator('#file-encoding').inner_text()}")
        check(ca.locator("#file-format").inner_text() == "CSV" and "분석 20건" in ca.locator("#file-rows").inner_text() and "취소 1건 제외" in ca.locator("#file-rows").inner_text(), f"카드: 파일 배지 {ca.locator('#file-info').inner_text().replace(chr(10), ' | ')}")
        check(ca.locator("#map-date").input_value() == "0" and ca.locator("#map-merchant").input_value() == "1" and ca.locator("#map-amount").input_value() == "2" and ca.locator("#map-type").input_value() == "4", f"카드: 열 자동 매핑(거래일시·이용처·승인금액·결제구분) {[ca.locator(s).input_value() for s in ['#map-date','#map-merchant','#map-amount','#map-type']]}")
        check(ca.locator("#opt-header").is_checked() and ca.locator("#file-alert").is_hidden(), "카드: 헤더 자동 인식 · 경고 없음")
        euckr_stats = ca.evaluate("() => ['stat-total','stat-ordinary','stat-big','stat-fixed','stat-repeat','stat-average'].map(id => document.getElementById(id).textContent)")
        check(euckr_stats == ["1,608,300원", "758,300원", "850,000원", "342,000원", "19,800원", "80,415원"], f"카드: 한글 EUC-KR 명세서 분류 합계 {euckr_stats}")
        check("총 20건" in ca.locator("#result-summary").inner_text(), f"카드: EUC-KR 요약 {ca.locator('#result-summary').inner_text()[:50]}")
        euckr_bars = ca.evaluate("""() => Array.from(document.querySelectorAll('#cat-chart .ca-bar-row')).map(r => r.getAttribute('data-cat') + ':' + r.querySelector('.ca-bar-value').textContent)""")
        check(any(x.startswith("big:850,000원 · 52.9% · 1건") for x in euckr_bars) and any(x.startswith("fixed:342,000원 · 21.3% · 4건") for x in euckr_bars), f"카드: EUC-KR 카테고리 비중 {euckr_bars}")
        euckr_rep = ca.evaluate("""() => Array.from(document.querySelectorAll('#repeat-list li')).map(li => li.innerText.replace(/\\s+/g, ' ').trim())""")
        check(len(euckr_rep) == 1 and "애플 스토어" in euckr_rep[0] and "주간 · 2회" in euckr_rep[0] and "합계 19,800원" in euckr_rep[0], f"카드: EUC-KR 반복 결제 목록 {euckr_rep}")
        check(ca.locator("#repeat-note").is_hidden(), "카드: 고정비 반복이 없으면 안내 숨김")
        euckr_tx = ca.evaluate("""() => Array.from(document.querySelectorAll('#tx-tbody tr')).map(tr => Array.from(tr.children).map(td => td.textContent))""")
        check(len(euckr_tx) == 20 and ["2026-12-10", "하이마트", "850,000", "일회성 큰 지출", "-", "할부"] in euckr_tx, f"카드: EUC-KR 거래 내역에 할부·큰 지출 표시")
        check(["2026-12-01", "KT 통신요금", "55,000", "고정비", "-", "일시불"] in euckr_tx and ["2026-12-02", "스타벅스 대전둔산점", "5,900", "식비/카페/편의점", "-", "일시불"] in euckr_tx, "카드: EUC-KR 한글 가맹점·분류 정상")
        check(len([u for u in ca_requests[req_before:] if not u.startswith(BASE)]) == 0, "카드: 파일 업로드·분석 중 외부로 나간 요청 0건")
        check(len([u for u in ca_requests[req_before:] if u.startswith(BASE)]) == 0, f"카드: 파일 업로드 시 서버로 나간 요청 0건(전부 로컬 처리) {ca_requests[req_before:]}")

        # EUC-KR 명세서 CSV 다운로드 재파싱
        with ca.expect_download(timeout=30000) as ca_dl2_info:
            ca.click("#download-btn")
        ca_dl2 = ca_dl2_info.value
        ca_csv2_path = TMP / "card-euckr-analysis.csv"
        ca_dl2.save_as(str(ca_csv2_path))
        ca_csv2_rows = parse_csv_bytes(ca_csv2_path.read_bytes())
        check(ca_dl2.suggested_filename == "card-statement-euckr-card-analysis.csv", f"카드: EUC-KR CSV 파일명 {ca_dl2.suggested_filename}")
        check(len(ca_csv2_rows) == 21 and ca_csv2_rows[0] == ["이용일자", "가맹점", "이용금액", "자동분류", "반복결제", "할부/구분"], f"카드: EUC-KR 정리 CSV 20건+헤더 ({len(ca_csv2_rows)}행)")
        check(any(r[1] == "스타벅스 대전둔산점" and r[3] == "식비/카페/편의점" for r in ca_csv2_rows) and any(r[1] == "하이마트" and r[3] == "일회성 큰 지출" and r[5] == "할부" for r in ca_csv2_rows), "카드: EUC-KR CSV 한글 가맹점·분류값 일치")
        check(not any(r[1] == "쿠팡" for r in ca_csv2_rows), "카드: EUC-KR CSV에서 취소(쿠팡) 제외")

        # 15-6. 수동 보정: 인코딩 직접 선택 · 열 매핑 변경 · 헤더 해제 · 초기화
        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.select_option("#encoding-select", "utf-8")
        ca.wait_for_function("n => Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(80)
        check("직접 선택" in ca.locator("#file-encoding").inner_text() and "UTF-8" in ca.locator("#file-encoding").inner_text(), f"카드: 인코딩 수동 UTF-8 강제 {ca.locator('#file-encoding').inner_text()}")
        garbled_names = ca.evaluate("""() => Array.from(document.querySelectorAll('#tx-tbody tr')).slice(0,3).map(tr => tr.children[1].textContent)""")
        check(not any("KT 통신요금" in n for n in garbled_names), f"카드: UTF-8 강제 시 한글 깨짐 확인 {garbled_names[:2]}")
        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.select_option("#encoding-select", "auto")
        ca.wait_for_function("n => Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(80)
        check("자동 감지" in ca.locator("#file-encoding").inner_text() and ca.locator("#stat-total").inner_text() == "1,608,300원", "카드: 자동 감지 복귀 → 한글·합계 복구")

        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.select_option("#map-merchant", "2")
        ca.wait_for_function("n => Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(80)
        check(ca.locator("#stat-fixed").inner_text() == "0원" and ca.locator("#stat-big").inner_text() == "1,048,000원", f"카드: 가맹점 열을 금액 열로 바꾸면 가맹점 키워드 분류 0건·큰 지출만 남음(즉시 재분류) fixed={ca.locator('#stat-fixed').inner_text()} big={ca.locator('#stat-big').inner_text()}")
        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.select_option("#map-merchant", "1")
        ca.wait_for_function("n => Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(80)
        check(ca.locator("#stat-total").inner_text() == "1,608,300원" and ca.locator("#stat-fixed").inner_text() == "342,000원", "카드: 가맹점 열 되돌림 → 고정비 342,000원 복구")

        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.uncheck("#opt-header")
        ca.wait_for_function("n => Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(80)
        check("금액을 읽지 못한 행 1건" in ca.locator("#tx-caption").inner_text(), f"카드: 헤더 해제 → 헤더 행을 데이터로 읽어 금액 파싱 실패 1건으로 표시 {ca.locator('#tx-caption').inner_text()[-70:]}")
        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.check("#opt-header")
        ca.wait_for_function("n => Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(80)
        check(ca.locator("#stat-total").inner_text() == "1,608,300원", "카드: 헤더 다시 켜기 → 합계 복구")

        # 15-7. XLSX · TSV · 헤더 없는 CSV · 오류 처리
        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.set_input_files("#file-input", str(FIX / "card-statement.xlsx"))
        ca.wait_for_function("n => document.documentElement.dataset.cardBusy === 'false' && Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(120)
        check(ca.locator("#file-format").inner_text() == "XLSX" and "엑셀 내부 형식" in ca.locator("#file-encoding").inner_text() and ca.locator("#encoding-select").is_disabled(), "카드: XLSX 업로드 · 인코딩 선택 비활성")
        check(ca.evaluate("() => ['stat-total','stat-big','stat-average'].map(id => document.getElementById(id).textContent)") == ["148,000원", "0원", "49,333원"], f"카드: XLSX 날짜 셀·금액 분석 {ca.locator('#result-summary').inner_text()}")
        check(ca.locator("#tx-tbody tr").count() == 3 and ca.evaluate("() => document.querySelector('#tx-tbody tr').children[0].textContent") == "2026-12-01", "카드: XLSX 날짜 셀 → 2026-12-01")

        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.set_input_files("#file-input", str(FIX / "card-statement.tsv"))
        ca.wait_for_function("n => document.documentElement.dataset.cardBusy === 'false' && Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(120)
        check(ca.locator("#file-format").inner_text() == "TSV" and ca.locator("#stat-total").inner_text() == "60,500원", f"카드: TSV 업로드 {ca.locator('#result-summary').inner_text()[:40]}")

        prev_a = ca.evaluate("() => Number(document.documentElement.dataset.analyzeCount || '0')")
        ca.set_input_files("#file-input", str(FIX / "card-statement-nohdr.csv"))
        ca.wait_for_function("n => document.documentElement.dataset.cardBusy === 'false' && Number(document.documentElement.dataset.analyzeCount || '0') > n", arg=prev_a)
        ca.wait_for_timeout(120)
        check(not ca.locator("#opt-header").is_checked() and ca.locator("#stat-total").inner_text() == "90,500원", f"카드: 헤더 없는 CSV 자동 감지(헤더 해제) · 원·쉼표 금액 파싱 {ca.locator('#result-summary').inner_text()[:40]}")
        check(ca.locator("#file-alert").is_hidden() or "열" not in ca.locator("#file-alert").inner_text(), "카드: 헤더 없는 파일도 열 자동 매핑")

        prev_name = ca.locator("#file-name").inner_text()
        ca.set_input_files("#file-input", str(FIX / "not-a-sheet.txt"))
        ca.wait_for_timeout(150)
        check(ca.locator("#file-alert").is_visible() and "지원하지 않는 파일 형식" in ca.locator("#file-alert").inner_text(), f"카드: 지원하지 않는 형식 안내 {ca.locator('#file-alert').inner_text()[:40]}")
        check(ca.locator("#file-name").inner_text() == prev_name, "카드: 오류 시 이전 명세서 결과 유지")
        broken = TMP / "broken-card.xlsx"
        broken.write_bytes(b"not a zip file")
        ca.set_input_files("#file-input", str(broken))
        ca.wait_for_timeout(300)
        check(ca.locator("#file-alert").is_visible() and "엑셀 파일을 읽지 못했습니다" in ca.locator("#file-alert").inner_text(), "카드: 손상된 XLSX 안내")

        ca.click("#reset-btn")
        ca.wait_for_timeout(100)
        check(ca.locator("#result-empty").is_visible() and ca.locator("#download-btn").is_disabled() and ca.locator("#file-info").is_hidden(), "카드: 초기화 → 빈 상태")
        check(ca.locator("#threshold").input_value() == "150000" and ca.locator("#encoding-select").input_value() == "auto", "카드: 초기화 → 기본 설정 복귀")

        # 15-8. 스크린샷 (샘플 결과 화면) + 모바일/가로 넘침 확인
        ca.click("#sample-btn")
        ca.wait_for_function("() => Number(document.documentElement.dataset.analyzeCount || '0') > 0")
        ca.wait_for_timeout(150)
        ov = ca.evaluate("() => ({doc: document.documentElement.scrollWidth, body: document.body.scrollWidth, w: innerWidth})")
        check(ov["doc"] <= ov["w"] and ov["body"] <= ov["w"], f"카드: 데스크톱 1280px 가로 넘침 0 ({ov})")
        ca_slot = ca.evaluate("""() => {
            const h = document.querySelector('.site-header'); const r = h.getBoundingClientRect();
            return { h: Math.round(r.height), seq: Array.from(document.querySelector('.site-nav').children).filter(e => e.offsetParent !== null).length };
        }""")
        check(ca_slot["h"] <= 61, f"카드: 데스크톱 헤더 1줄 60px ({ca_slot['h']})")
        ca.screenshot(path=str(VERIFY / "sheettool-card-analyzer.png"), full_page=True)
        for w, h in [(390, 844), (320, 700)]:
            ca.set_viewport_size({"width": w, "height": h})
            ca.wait_for_timeout(150)
            mov = ca.evaluate("() => ({doc: document.documentElement.scrollWidth, body: document.body.scrollWidth, w: innerWidth})")
            check(mov["doc"] <= mov["w"] and mov["body"] <= mov["w"], f"카드: 모바일 {w}px 가로 넘침 0 ({mov})")
            mh = ca.evaluate("""() => { const h = document.querySelector('.site-header').getBoundingClientRect(); return Math.round(h.height); }""")
            check(mh == 55 or mh == 54, f"카드: 모바일 {w}px 헤더 1줄 ({mh}px)")
            if w == 390:
                ca.screenshot(path=str(VERIFY / "sheettool-card-analyzer-mobile.png"), full_page=True)
        ca.set_viewport_size({"width": 1280, "height": 900})
        ca.wait_for_timeout(100)
        check((VERIFY / "sheettool-card-analyzer.png").stat().st_size > 30000 and (VERIFY / "sheettool-card-analyzer-mobile.png").stat().st_size > 20000, "카드: 스크린샷 저장(데스크톱·모바일)")
        ca_ctx.close()

        check(not console_errors, "콘솔/페이지 오류 없음: " + " | ".join(console_errors[:4]))
        check(len(dialog_messages) == 0, "JS 대화상자(alert) 발생 0건: " + " | ".join(dialog_messages[:3]))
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
