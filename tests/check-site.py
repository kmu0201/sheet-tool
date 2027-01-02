#!/usr/bin/env python3
"""엑셀·CSV 변환기 정적 검사 — 파일·메타·SEO·드롭다운 6개 순서·FAQ JSON-LD 일치·XSS 위생·로컬 번들 확인."""
import hashlib
import html
import json
import pathlib
import re
import sys
import xml.etree.ElementTree as ET

ROOT = pathlib.Path(__file__).resolve().parents[1]
DOMAIN = "https://sheettool.modudot.com/"
VENDOR_SHA256 = "cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41"
EUCKR_TABLE_SHA256 = "4689527f32da1818c32c2360097edfa237bb8fb759e9985336e31b8d986cf15d"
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
FORBIDDEN_EMAIL_PART = "tgseyeeulb"[::-1]
errors = []
checks = 0


def check(cond, label):
    global checks
    checks += 1
    if cond:
        print("  ✓", label)
    else:
        errors.append(label)
        print("  ✗", label)


def norm(s):
    s = re.sub(r"<[^>]+>", " ", s)
    s = html.unescape(s)
    return re.sub(r"\s+", " ", s).strip()


def main():
    print("== 파일 · 도메인 메타 ==")
    required = [
        "index.html", "card-analyzer.html", "diff-merge.html", "merge-split.html", "mask-sheet.html",
        "guide-euckr.html", "about.html", "privacy.html", "terms.html", "404.html",
        "styles.css", "core.js", "euckr.js", "app.js", "card-core.js", "card-analyzer.js",
        "diff-core.js", "diff-merge.js", "merge-core.js", "merge-split.js", "mask-core.js", "mask-sheet.js",
        "share.js", "favicon.svg", "CNAME",
        "robots.txt", "sitemap.xml", "ads.txt", "_config.yml", "README.md",
        "vendor/xlsx.full.min.js", "vendor/xlsx.LICENSE.txt", "vendor/README.md",
        "tools/gen-euckr.py", "tests/check-site.py", "tests/browser-check.py",
        "tests/make-test-fixtures.py",
    ]
    for f in required:
        check((ROOT / f).is_file(), f"{f} 존재")
    cfg = (ROOT / "_config.yml").read_text(encoding="utf-8") if (ROOT / "_config.yml").is_file() else ""
    check("exclude:" in cfg and "tests" in cfg and "README.md" in cfg, "_config.yml: tests·README.md 배포 산출물 제외")
    check(not (ROOT / ".nojekyll").exists(), ".nojekyll 없음(Jekyll exclude 적용)")
    check((ROOT / "CNAME").read_text(encoding="utf-8").strip() == "sheettool.modudot.com", "CNAME = sheettool.modudot.com")
    check((ROOT / "ads.txt").read_text(encoding="utf-8").strip() == "google.com, pub-3354868182171200, DIRECT, f08c47fec0942fa0", "ads.txt 정확히 일치")
    robots = (ROOT / "robots.txt").read_text(encoding="utf-8")
    check("User-agent: *" in robots and "Allow: /" in robots and "Sitemap: https://sheettool.modudot.com/sitemap.xml" in robots, "robots.txt 내용")
    st = ET.parse(ROOT / "sitemap.xml").getroot()
    ns = {"s": "http://www.sitemaps.org/schemas/sitemap/0.9"}
    locs = [e.text.strip() for e in st.findall(".//s:loc", ns)]
    lastmods = [e.text.strip() for e in st.findall(".//s:lastmod", ns)]
    check(locs == ["https://sheettool.modudot.com/", "https://sheettool.modudot.com/card-analyzer.html",
                   "https://sheettool.modudot.com/diff-merge.html", "https://sheettool.modudot.com/merge-split.html",
                   "https://sheettool.modudot.com/mask-sheet.html",
                   "https://sheettool.modudot.com/guide-euckr.html",
                   "https://sheettool.modudot.com/about.html",
                   "https://sheettool.modudot.com/privacy.html", "https://sheettool.modudot.com/terms.html"],
          f"sitemap URL 9개 정확히 일치 {locs}")
    lm_map = dict(zip(locs, lastmods))
    check(len(set(lastmods)) == 1 and lastmods[0] == "2027-01-03",
          f"sitemap lastmod 9개 모두 2027-01-03 ({set(lastmods)})")

    print("== 공개 이메일 · 금지 문자열 ==")
    all_repo_files = [p for p in ROOT.rglob("*") if p.is_file() and ".git" not in p.parts
                      and "tests" not in p.parts and "__pycache__" not in p.parts]
    hits = []
    for p in all_repo_files:
        try:
            text = p.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            continue
        if FORBIDDEN_EMAIL_PART in text:
            hits.append(str(p.relative_to(ROOT)))
    check(len(hits) == 0, f"금지 이메일 문자열 0건 (검사 {len(all_repo_files)}개 파일) {hits}")
    for f in ["index.html", "guide-euckr.html", "about.html", "privacy.html", "terms.html"]:
        t = (ROOT / f).read_text(encoding="utf-8")
        check(t.count("contact@modudot.com") >= 1, f"{f}: contact@modudot.com 포함")
    for f in ["guide-euckr.html", "about.html", "privacy.html", "terms.html"]:
        t = (ROOT / f).read_text(encoding="utf-8")
        check('href="mailto:contact@modudot.com"' in t, f"{f}: mailto:contact@modudot.com 링크")

    print("== SheetJS 로컬 번들 ==")
    vendor = (ROOT / "vendor/xlsx.full.min.js").read_bytes()
    digest = hashlib.sha256(vendor).hexdigest()
    check(digest == VENDOR_SHA256, f"vendor/xlsx.full.min.js SHA-256 = 공식 0.20.3 배포본 ({digest[:16]}…)")
    check(len(vendor) == 951904, f"vendor/xlsx.full.min.js 크기 951,904바이트 ({len(vendor)})")
    vtext = vendor.decode("utf-8", errors="ignore")
    check("XLSX" in vtext and "sheet_to_json" in vtext and "aoa_to_sheet" in vtext, "SheetJS UMD 번들 내용 확인")
    for bad in ["eval(", "new Function", "Function(", "fetch(", "XMLHttpRequest", "document.write", "localStorage", "sendBeacon", "WebSocket"]:
        check(bad not in vtext, f"vendor xlsx에 {bad} 없음")
    check(vtext.count("innerHTML") == 1 and 'hasAttribute("data-v")' in vtext, "vendor innerHTML은 DOM 표 읽기(table_to_book) 한 곳에만 존재")
    lic = (ROOT / "vendor/xlsx.LICENSE.txt").read_text(encoding="utf-8")
    check("Apache License" in lic and "Version 2.0" in lic, "vendor/xlsx.LICENSE.txt Apache-2.0 전문 유지")
    vreadme = (ROOT / "vendor/README.md").read_text(encoding="utf-8")
    check("0.20.3" in vreadme and VENDOR_SHA256 in vreadme and "cdn.sheetjs.com/xlsx-0.20.3" in vreadme, "vendor/README.md 버전·출처·해시 기록")

    print("== euckr.js (CP949 인코더 표) ==")
    euckr = (ROOT / "euckr.js").read_text(encoding="utf-8")
    check("HANGUL_COUNT = 11172" in euckr and "SheetEuckr" in euckr, "euckr.js: 한글 음절 11,172 · SheetEuckr 노출")
    check(EUCKR_TABLE_SHA256 in euckr, "euckr.js: 생성 표 SHA-256 기록 일치")
    check("function encode(str)" in euckr and "unencodable" in euckr, "euckr.js: encode()·비표현 글자 개수 반환")
    for bad in ["eval(", "new Function", "fetch(", "XMLHttpRequest", "document.write", "innerHTML", "localStorage"]:
        check(bad not in euckr, f"euckr.js에 {bad} 없음")
    gen = (ROOT / "tools/gen-euckr.py").read_text(encoding="utf-8")
    check("cp949" in gen and "euckr.js" in gen, "tools/gen-euckr.py: Python cp949 표준 코덱에서 표 생성")

    print("== index.html 메타·SEO·보안 위생 ==")
    index = (ROOT / "index.html").read_text(encoding="utf-8")
    check('<html lang="ko">' in index and 'name="viewport"' in index, "한국어 문서 + viewport")
    check('<meta http-equiv="Content-Security-Policy"' in index, "CSP meta 태그 존재")
    m = re.search(r'<meta http-equiv="Content-Security-Policy" content="([^"]+)"', index)
    csp = m.group(1) if m else ""
    check("default-src 'self'" in csp and "object-src 'none'" in csp and "base-uri 'self'" in csp, "CSP: default-src self · object-src none · base-uri self")
    check("script-src 'self'" in csp and "pagead2.googlesyndication.com" in csp, "CSP script-src: 로컬 + AdSense만 허용")
    check("unsafe-eval" not in csp, "CSP에 unsafe-eval 없음")
    check("frame-ancestors" not in csp and "report-uri" not in csp, "CSP meta 제약 위반 지시어 없음")
    check(f'<link rel="canonical" href="{DOMAIN}">' in index, "canonical = https://sheettool.modudot.com/")
    for prop in ["og:type", "og:site_name", "og:title", "og:description", "og:url", "og:locale"]:
        check(f'property="{prop}"' in index, f"{prop} 메타 존재")
    check(f'property="og:url" content="{DOMAIN}"' in index, "og:url 일치")
    check('name="twitter:card"' in index, "twitter:card 메타")
    check("100% 기기 내부 처리 — 파일이 서버로 전송되지 않습니다" in index, "상단 기기 내부 처리 배지 문구")
    check("100% 브라우저 처리" in index, "title에 100% 브라우저 처리 표기")
    check('name="description"' in index and "UTF-8 BOM" in index and "EUC-KR" in index, "description에 인코딩 핵심 내용")
    check("엑셀·CSV 변환기" in index, "서비스명 엑셀·CSV 변환기 표기")
    check("pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=ca-pub-3354868182171200" in index, "AdSense 스크립트 포함")
    check('<meta name="naver-site-verification" content="e1d74f4ebd7f21afcabfcd8d6ed22dcd6f5e196f" />' in index, "네이버 서치어드바이저 소유확인 메타 태그")

    srcs = re.findall(r'<script[^>]+src="([^"]+)"', index)
    allowed = [s for s in srcs if s.startswith("https://pagead2.googlesyndication.com/") or s.startswith("./")]
    check(srcs == allowed, f"외부 스크립트는 AdSense뿐 ({srcs})")
    check([s for s in srcs if s.startswith("./")] == ["./vendor/xlsx.full.min.js?v=20", "./euckr.js?v=20", "./core.js?v=20", "./app.js?v=20", "./pwa.js?v=20"],
          "로컬 스크립트 로드 순서 xlsx → euckr → core → app → pwa · ?v=20")
    check(not re.search(r'<link[^>]+rel="stylesheet"[^>]+href="https?://|href="https?://[^"]+"[^>]*rel="stylesheet"', index), "외부 CSS/CDN 링크 없음")
    for cdn in ["cdn.jsdelivr.net", "unpkg.com", "cdnjs", "cdn.sheetjs.com"]:
        check(cdn not in index, f"index에 {cdn} 주소 없음")
    check("integrity=" not in index, "CDN SRI 불필요(로컬 번들)")

    print("== 도구 UI 구조 (필수 입력·옵션·출력 요소) ==")
    for dom_id in ["dropzone", "file-input", "paste-input", "paste-format", "paste-load", "file-alert", "file-info",
                   "sheet-group", "sheet-select", "encoding-select", "opt-header", "opt-empty", "opt-dedupe",
                   "dedupe-mode", "dedupe-col", "sort-col", "sort-dir", "filter-text", "column-checks", "col-all",
                   "col-none", "format-select", "opt-bom", "opt-json-pretty", "download-btn", "copy-btn",
                   "reset-btn", "result-summary", "preview-table", "preview-thead", "preview-tbody",
                   "preview-empty", "preview-area", "preview-caption", "stat-source-rows", "stat-result-rows",
                   "stat-cols", "stat-empty", "stat-dup", "stat-filter", "action-status"]:
        check(f'id="{dom_id}"' in index, f"index.html #{dom_id}")
    fi = re.search(r'<input type="file" id="file-input"[^>]*>', index)
    check(fi is not None and all(ext in fi.group(0) for ext in [".xlsx", ".xls", ".csv", ".tsv", ".json"]), "파일 입력 accept: .xlsx .xls .csv .tsv .json")
    enc = re.search(r'<select id="encoding-select">(.*?)</select>', index, re.S)
    check(enc is not None and [v for v in re.findall(r'value="([^"]+)"', enc.group(1))] == ["auto", "utf-8", "euc-kr"],
          "인코딩 선택: 자동 감지 · UTF-8 · EUC-KR(CP949)")
    fmt = re.search(r'<select id="format-select">(.*?)</select>', index, re.S)
    check(fmt is not None and [v for v in re.findall(r'value="([^"]+)"', fmt.group(1))] == ["xlsx", "csv", "csv-euckr", "tsv", "json"],
          "출력 형식 5종: XLSX · CSV(UTF-8) · CSV(EUC-KR) · TSV · JSON")
    check('value="csv" selected' in (fmt.group(1) if fmt else ""), "기본 출력 형식 = CSV (UTF-8, BOM 옵션)")
    check('id="opt-bom" checked' in index, "UTF-8 BOM 기본 켜짐 (엑셀 한글 안 깨짐)")
    check('id="opt-header" checked' in index and 'id="opt-empty" checked' in index, "헤더 사용·빈 행 제거 기본 켜짐")
    check('id="opt-dedupe">' in index or 'id="opt-dedupe" >' in index, "중복 행 제거 기본 꺼짐(선택 시)")
    check('id="sort-col"' in index and "오름차순" in index and "내림차순" in index, "정렬 기준 열·방향 옵션")
    check("최대 100행" in index, "미리보기 최대 100행 안내")
    check("localStorage" not in index and "sessionStorage" not in index, "index.html: 브라우저 저장소 사용 없음")

    print("== 레이아웃 개선 (설정 접기 · 모바일 순서 · QHD/4K 확장) ==")
    layout_css = (ROOT / "styles.css").read_text(encoding="utf-8")
    check('<details class="option-fold" id="more-options">' in index, "추가 정리 옵션 아코디언: details.option-fold 기본 닫힘(open 없음)")
    check('<details class="settings-fold" id="settings-fold" open>' in index, "설정 패널 접기: details.settings-fold 기본 열림")
    fold_start = index.index('id="more-options"')
    fold_end = index.index('id="format-select"')
    fold_html = index[fold_start:fold_end]
    check("</details>" in fold_html, "아코디언이 출력 형식 앞에서 닫힘")
    for adv in ['id="opt-dedupe"', 'id="dedupe-mode"', 'id="dedupe-col"', 'id="sort-col"', 'id="sort-dir"', 'id="filter-text"', 'id="column-checks"', 'id="col-all"', 'id="col-none"']:
        check(adv in fold_html, f"아코디언 안: {adv}")
    for core in ['id="opt-header"', 'id="opt-empty"', 'id="encoding-select"']:
        check(index.index(core) < fold_start, f"핵심 옵션은 아코디언 밖(기본 노출): {core}")
    for out in ['id="format-select"', 'id="opt-bom"', 'id="opt-json-pretty"', 'id="download-btn"', 'id="copy-btn"', 'id="reset-btn"']:
        check(index.index(out) > fold_end - 1, f"출력·저장 옵션은 아코디언 밖(기본 노출): {out}")
    check('id="more-options-badge"' in index and 'more-options-badge' in (ROOT / "app.js").read_text(encoding="utf-8"), "아코디언 적용 중 배지(app.js 연결)")
    results_pos = index.index('<section class="panel results-panel"')
    settings_pos = index.index('<aside class="panel settings-panel"')
    check(results_pos < settings_pos, "DOM 순서: 결과 패널 → 설정 패널 (모바일 <960px에서 업로드 → 결과 → 설정)")
    check("--max: clamp(1040px, 90vw, 1360px);" in layout_css, "QHD·4K 확장: --max clamp(1040px, 90vw, 1360px)")
    m24 = re.search(r"@media \(min-width: 2400px\)\s*\{\s*:root \{ --max: 1440px; \}\s*\}", layout_css)
    check(m24 is not None, "4K(>=2400px): --max 1440px 중앙 정렬")
    check(".wrap { width: 100%; max-width: var(--max); margin: 0 auto;" in layout_css, ".wrap가 --max로 중앙 정렬")
    check(".results-panel { grid-column: 2; grid-row: 1; }" in layout_css and ".settings-panel { grid-column: 1; grid-row: 1; position: sticky; top: 76px; }" in layout_css,
          "데스크톱(>=960px): 설정 왼쪽 고정 · 결과 오른쪽 grid 배치")
    check(".settings-summary {" in layout_css and ".settings-body {" in layout_css, "설정 패널 접기 CSS(.settings-summary)")
    check(".option-fold {" in layout_css and ".option-fold-summary {" in layout_css and ".option-fold-body {" in layout_css, "아코디언 CSS(.option-fold)")
    check("grid-template-columns: auto minmax(0, 1fr) auto;" in layout_css, "데스크톱 한 줄 드롭존(grid 3열)")
    check(".btn-row { display: flex; gap: 8px; }" in layout_css, "복사·초기화 버튼 한 줄(.btn-row)")
    check(index.count('name="naver-site-verification"') == 1, "naver-site-verification 메타 1회 유지")
    check("(modudot)" not in index and "모두닷" in index, "모두닷 단일 표기 유지")
    for f in ["index.html", "guide-euckr.html", "about.html", "privacy.html", "terms.html", "404.html"]:
        t = (ROOT / f).read_text(encoding="utf-8")
        mc = re.search(r'<meta http-equiv="Content-Security-Policy" content="([^"]+)"', t)
        ccsp = mc.group(1) if mc else ""
        script_src = re.search(r"script-src ([^;]+)", ccsp)
        connect_src = re.search(r"connect-src ([^;]+)", ccsp)
        check(script_src is not None and "https://static.cloudflareinsights.com" in script_src.group(1)
              and connect_src is not None and "https://cloudflareinsights.com" in connect_src.group(1),
              f"{f}: CSP Cloudflare Web Analytics 허용 유지")

    print("== 모든 HTML 페이지 공통 메뉴·링크 ==")
    html_files = sorted(ROOT.glob("*.html"))
    for f in html_files:
        text = f.read_text(encoding="utf-8")
        if f.name == "404.html":
            continue
        menu = re.search(r'id="modudot-menu-life"[^>]*>(.*?)\n        </div>\n      </details>', text, re.S)
        if not menu:
            check(False, f"{f.name}: 모두닷 서비스 메뉴 존재")
        else:
            menu_html = menu.group(1)
            titles = re.findall(r'<span class="modudot-menu-title"[^>]*>([^<]+)</span>', menu_html)
            check(titles == ["💰 생활·금융", "📁 문서·이미지", "💼 비즈니스"], f"{f.name}: 서비스 메뉴 3그룹 제목 {titles}")
            groups = re.findall(r'<div class="modudot-menu-group"[^>]*>(.*?)</div>', menu_html, re.S)
            group_names = [re.findall(r'>([^<>]+)</a>', g) for g in groups]
            check(group_names == [["생활·금융 계산기", "계약·서류 점검", "오늘 환율"],
                                  ["이미지 편집기", "PDF 생성·편집기", "엑셀·CSV 변환기"],
                                  ["QR 생성기", "SEO·마케팅 도구", "네트워크·보안 도구"]],
                  f"{f.name}: 서비스 메뉴 3그룹 9개 구성 {group_names}")
            names = re.findall(r'>([^<>]+)</a>', menu_html)
            check(names == SERVICE_NAMES, f"{f.name}: 서비스 메뉴 9개 순서 {names}")
            urls = re.findall(r'<a href="([^"]+)"', menu_html)
            check(urls == SERVICE_URLS, f"{f.name}: 서비스 링크 URL 9개 순서 일치(네트워크·보안 도구 맨 끝)")
        check(text.count('<details class="nav-tools">') == 1, f"{f.name}: 전체 도구 드롭다운 1개만 유지")
        check(text.count('aria-current="page"') == (2 if f.name == 'guide-euckr.html' else 1) and 'href="https://sheettool.modudot.com/" aria-current="page">엑셀·CSV 변환기</a>' in text,
              f"{f.name}: 현재 페이지 엑셀·CSV 변환기 표시")
        check('<a class="brand" href="https://modudot.com/" aria-label="모두닷 홈">' in text and '<span class="brand-mark" aria-hidden="true">m</span>' in text,
              f"{f.name}: 헤더 브랜드 m 모두닷 → modudot.com")
        hdr = re.search(r'<header class="site-header">.*?</header>', text, re.S).group(0)
        order = [hdr.index('class="pwa-install-btn" href="https://modudot.com/install"'), hdr.index('<details class="nav-tools">'),
                 hdr.index('href="./guide-euckr.html"'), hdr.index('href="https://modudot.com/about"')]
        check(order == sorted(order), f"{f.name}: 헤더 순서 설치 → 전체 도구 ▾ → 가이드 → 소개")
        check('class="pwa-install-btn" href="https://modudot.com/install"' in hdr and 'id="pwaInstallBtn"' not in hdr and 'id="pwaInstallTip"' not in hdr,
              f"{f.name}: 설치 링크는 항상 보이는 https://modudot.com/install 소프트링크(옛 숨김 버튼 제거)")
        check(hdr.count('<details class="nav-more">') == 1 and 'id="navMobileToggle"' in hdr and 'aria-controls="site-menu"' in hdr,
              f"{f.name}: 모바일 ≡ 시트(54px 1줄)")
        check('modudot-bar' not in text and 'modudot-toggle' not in text and 'class="modudot-brand"' not in text,
              f"{f.name}: 옛 2단 헤더(modudot-bar) 제거")
        for mm in re.finditer(r'<a\b[^>]*target="_blank"[^>]*>', text):
            check('rel="noopener noreferrer"' in mm.group(0), f"{f.name}: _blank 링크 rel=noopener noreferrer")
        check('rel="icon"' in text and 'lang="ko"' in text, f"{f.name}: lang·favicon")
        check('<meta http-equiv="Content-Security-Policy"' in text, f"{f.name}: CSP meta")
        check(text.count('href="https://sheettool.modudot.com/') >= 1, f"{f.name}: sheettool 링크")
        check('href="./privacy.html"' in text and 'href="./terms.html"' in text and 'href="./about.html"' in text, f"{f.name}: 정책 페이지 링크")
        check('href="https://modudot.com/"' in text, f"{f.name}: 모두닷 홈 링크")

    print("== guide-euckr.html 가이드 페이지 ==")
    guide_html = (ROOT / "guide-euckr.html").read_text(encoding="utf-8")
    check('<link rel="canonical" href="https://sheettool.modudot.com/guide-euckr.html">' in guide_html, "guide canonical = https://sheettool.modudot.com/guide-euckr.html")
    check('property="og:url" content="https://sheettool.modudot.com/guide-euckr.html"' in guide_html, "guide og:url 일치")
    check('property="og:type" content="article"' in guide_html, "guide og:type article")
    for prop in ["og:site_name", "og:title", "og:description", "og:locale"]:
        check(f'property="{prop}"' in guide_html, f"guide {prop} 메타 존재")
    check('name="twitter:card"' in guide_html, "guide twitter:card 메타")
    check('<meta http-equiv="Content-Security-Policy"' in guide_html, "guide CSP meta 태그 존재")
    mg = re.search(r'<meta http-equiv="Content-Security-Policy" content="([^"]+)"', guide_html)
    gcsp = mg.group(1) if mg else ""
    check("default-src 'self'" in gcsp and "object-src 'none'" in gcsp and "base-uri 'self'" in gcsp, "guide CSP 기본 지시어")
    check("script-src 'self'" in gcsp and "pagead2.googlesyndication.com" in gcsp, "guide CSP script-src 로컬 + AdSense")
    check("pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=ca-pub-3354868182171200" in guide_html, "guide AdSense 스크립트 포함")
    guide_srcs = re.findall(r'<script[^>]+src="([^"]+)"', guide_html)
    guide_allowed = [s for s in guide_srcs if s.startswith("https://pagead2.googlesyndication.com/") or s.startswith("./")]
    check(guide_srcs == guide_allowed, f"guide 외부 스크립트는 AdSense뿐 ({guide_srcs})")
    check([s for s in guide_srcs if s.startswith("./")] == ["./pwa.js?v=20"], "guide 로컬 스크립트는 pwa.js만 (?v=20)")
    check('href="./index.html#tool"' in guide_html, "guide → 엑셀·CSV 변환기 CTA 버튼")
    check('href="./index.html#guide"' in guide_html, "guide → 사용 가이드 링크")
    check('href="./guide-euckr.html"' in index, "index → guide-euckr.html 내부 링크")
    check("EUC-KR" in guide_html and "UTF-8" in guide_html and "BOM" in guide_html, "guide: EUC-KR·UTF-8·BOM 안내")
    check("텍스트/CSV에서" in guide_html, "guide: 엑셀 텍스트/CSV 가져오기 절차 안내")
    check("앞자리 0" in guide_html, "guide: 앞자리 0 보존 팁 안내")
    gld_scripts = re.findall(r'<script type="application/ld\+json">(.*?)</script>', guide_html, re.S)
    check(len(gld_scripts) == 1, "guide: JSON-LD 스크립트 1개")
    gld = json.loads(gld_scripts[0])
    ggraph = gld.get("@graph", [])
    gtypes = [x.get("@type") for x in ggraph]
    check("Article" in gtypes and "BreadcrumbList" in gtypes and "FAQPage" in gtypes, "guide: JSON-LD Article·BreadcrumbList·FAQPage")
    gfaq = next(x for x in ggraph if x.get("@type") == "FAQPage")
    gqs = gfaq["mainEntity"]
    check(len(gqs) >= 3, f"guide: FAQPage 질문 {len(gqs)}개 (≥3)")
    check(all(q["acceptedAnswer"]["text"].strip() for q in gqs), "guide: 모든 FAQ 답변 비어 있지 않음")
    gvisible = re.findall(r'<details class="faq-item">\s*<summary>(.*?)</summary>\s*<div class="faq-a"><p>(.*?)</p></div>', guide_html, re.S)
    check(len(gvisible) == len(gqs), f"guide: 화면 FAQ 개수 == JSON-LD ({len(gvisible)}/{len(gqs)})")
    gmatch = True
    for (vq, va), lq in zip(gvisible, gqs):
        if norm(vq) != lq["name"].strip() or norm(va) != lq["acceptedAnswer"]["text"].strip():
            gmatch = False
            print("    불일치:", norm(vq)[:40], "|", lq["name"][:40])
    check(gmatch, "guide: 화면 FAQ 문구 == FAQPage JSON-LD 문구")
    garticle = re.search(r'<article class="prose">.*?</article>', guide_html, re.S)
    gkorean = len(re.sub(r"\s+", "", norm(garticle.group(0) if garticle else "")))
    check(gkorean >= 1200, f"guide: 본문 분량 {gkorean}자 (≥1,200)")

    print("== guide-euckr.html 3초 해결 가이드 보강 · 함께 쓰면 좋은 도구 ==")
    check('class="quick-check"' in guide_html and "3초 해결 체크리스트" in guide_html, "guide: 3초 해결 체크리스트 블록")
    check("3가지 빠른 확인" in guide_html and "① 파일이 정상인지" in guide_html and "② 깨진 글자 모양" in guide_html and "③ BOM이 있는지" in guide_html, "guide: 3가지 빠른 확인")
    check("CP949" in guide_html and "EUC-KR" in guide_html and "UTF-8 BOM" in guide_html, "guide: EUC-KR·CP949·UTF-8 BOM 안내")
    check(guide_html.count('href="./index.html#tool"') >= 2, "guide: 변환 CTA 버튼 2곳 이상")
    check(len(gqs) >= 8, f"guide: FAQPage 질문 {len(gqs)}개 (≥8)")
    grm = re.search(r'<section class="related-block" id="related".*?</section>', guide_html, re.S)
    check(grm is not None and grm.group(0).count('class="related-card"') >= 5, "guide: 함께 쓰면 좋은 도구 카드 ≥5")
    for _h in ["https://pdftool.modudot.com/invoice.html", "https://pdftool.modudot.com/stamp.html",
               "https://doccheck.modudot.com/employment-contract.html", "https://doccheck.modudot.com/freelance-contract.html",
               "https://doccheck.modudot.com/jeonse-contract.html", "https://calculator.modudot.com/freelance-tax.html"]:
        check(grm is not None and ('href="%s"' % _h) in grm.group(0), f"guide: 관련 도구 링크 {_h}")
    check(grm is not None and guide_html.index('id="related"') < guide_html.index('<footer'), "guide: #related가 푸터 앞")
    irm = re.search(r'<section[^>]+id="related".*?</section>', index, re.S)
    check(irm is not None and irm.group(0).count('class="related-card"') >= 5, "index: 함께 쓰면 좋은 도구 카드 ≥5")
    for _h in ["https://pdftool.modudot.com/invoice.html", "https://doccheck.modudot.com/", "https://doccheck.modudot.com/employment-contract.html",
               "https://doccheck.modudot.com/freelance-contract.html"]:
        check(irm is not None and ('href="%s"' % _h) in irm.group(0), f"index: 관련 도구 링크 {_h}")
    check(irm is not None and index.index('id="related"') < index.index('<footer') and re.search(r'<section[^>]+id="related".*?</section>.*</main>', index, re.S) is not None, "index: #related가 본문 뒤·푸터 앞(main 안)")

    print("== FAQ · JSON-LD · 본문 분량 ==")
    ld_scripts = re.findall(r'<script type="application/ld\+json">(.*?)</script>', index, re.S)
    check(len(ld_scripts) == 1, "JSON-LD 스크립트 1개")
    ld = json.loads(ld_scripts[0])
    graph = ld.get("@graph", [])
    types = [g.get("@type") for g in graph]
    check("WebApplication" in types and "WebSite" in types and "FAQPage" in types, "JSON-LD WebApplication·WebSite·FAQPage")
    app_ld = next(g for g in graph if g.get("@type") == "WebApplication")
    check(app_ld.get("url") == DOMAIN, "WebApplication url 일치")
    faq_ld = next(g for g in graph if g.get("@type") == "FAQPage")
    qs = faq_ld["mainEntity"]
    check(len(qs) >= 8, f"FAQPage 질문 {len(qs)}개 (≥8)")
    check(all(q["acceptedAnswer"]["text"].strip() for q in qs), "모든 FAQ 답변 비어 있지 않음")

    visible_q = re.findall(r'<details class="faq-item">\s*<summary>(.*?)</summary>\s*<div class="faq-a"><p>(.*?)</p></div>', index, re.S)
    check(len(visible_q) == len(qs), f"화면 FAQ 개수 == JSON-LD ({len(visible_q)}/{len(qs)})")
    match = True
    for (vq, va), lq in zip(visible_q, qs):
        if norm(vq) != lq["name"].strip() or norm(va) != lq["acceptedAnswer"]["text"].strip():
            match = False
            print("    불일치:", norm(vq)[:40], "|", lq["name"][:40])
    check(match, "화면 FAQ 문구 == FAQPage JSON-LD 문구")

    faq_section = re.search(r'<section[^>]+id="faq".*?</section>', index, re.S).group(0)
    faq_more = re.search(r'<details class="faq-more">\s*<summary>질문 더 보기 \((\d+)개\)</summary>\s*<div class="faq-more-list">', faq_section, re.S)
    check(faq_more is not None, "FAQ 더보기 접기(details.faq-more) 존재")
    if faq_more:
        before_more, after_more = faq_section.split('<details class="faq-more">', 1)
        rest_count = after_more.count('<details class="faq-item">')
        check(int(faq_more.group(1)) == rest_count == len(qs) - 4, f"FAQ 더보기 {faq_more.group(1)}개 == 접힌 FAQ {rest_count}개 (전체 {len(qs)}개 중 4개만 바로 노출)")
        check(before_more.count('<details class="faq-item">') == 4, "FAQ 처음 4개만 바로 노출")

    guide = re.search(r'<section[^>]+id="guide".*?</section>', index, re.S)
    faq = re.search(r'<section[^>]+id="faq".*?</section>', index, re.S)
    content = norm((guide.group(0) if guide else "") + " " + (faq.group(0) if faq else ""))
    korean_chars = len(re.sub(r"\s+", "", content))
    check(korean_chars >= 1500, f"가이드+FAQ 본문 분량 {korean_chars}자 (≥1,500)")

    print("== JS 보안 위생 (XSS 방지) ==")
    for f in ["app.js", "core.js", "euckr.js"]:
        js = (ROOT / f).read_text(encoding="utf-8")
        check(not re.search(r"innerHTML|outerHTML|insertAdjacentHTML|document\.write", js), f"{f}: HTML 주입 API 미사용")
        check("eval(" not in js and "new Function" not in js, f"{f}: eval/new Function 없음")
    app_js = (ROOT / "app.js").read_text(encoding="utf-8")
    core_js = (ROOT / "core.js").read_text(encoding="utf-8")
    check("textContent" in app_js and "createElement" in app_js, "app.js: createElement + textContent 사용")
    check("textContent" in app_js and app_js.count("textContent") >= 10, "app.js: 모든 셀 값은 textContent로만 출력")
    check("localStorage" not in app_js and "sessionStorage" not in app_js and "indexedDB" not in app_js, "app.js: 브라우저 저장소 미사용")
    check("fetch(" not in app_js and "XMLHttpRequest" not in app_js and "sendBeacon" not in app_js, "app.js: 파일 전송 API 없음")
    check("FormData" not in app_js, "app.js: FormData 업로드 없음")
    check("innerHTML" not in core_js and "fetch(" not in core_js and "XMLHttpRequest" not in core_js, "core.js: DOM 주입·네트워크 미사용")
    check("XLSX.read(bytes, { type: 'array'" in app_js, "app.js: XLSX는 type array로만 읽음(HTML 문자열 미전달)")
    check("table_to_book" not in app_js and "sheet_to_html" not in app_js, "app.js: SheetJS DOM/HTML 표 함수 미사용")
    check("createElement('script')" not in app_js and 'createElement("script")' not in app_js, "app.js: 스크립트 요소 동적 생성 없음")
    check("periodic" not in index and "<script>alert(" not in index, "index.html: 실행 가능한 악성 예시 스크립트 원문 없음(엔티티 이스케이프)")
    check("&lt;script&gt;alert(1)&lt;/script&gt;" in index, "index.html: FAQ의 악성 예시는 &lt;script&gt;로 이스케이프")
    check("\\u003cscript\\u003e" in index, "JSON-LD: <script> 문자열은 \\u003c 이스케이프")
    check("SheetCore" in core_js and "SheetCore" in app_js and "SheetEuckr" in app_js, "core·euckr 전역 모듈 연결")
    check("XLSX" in app_js, "app.js: SheetJS 전역 사용")
    check("processTable" in core_js and "parseDelimited" in core_js and "parseJsonToRows" in core_js and "toCSV" in core_js and "toTSV" in core_js and "rowsToJson" in core_js,
          "core.js: 파서·파이프라인·직렬화 함수 존재")
    check("detectEncoding" in core_js and "decodeBytes" in core_js and "TextDecoder('euc-kr')" in core_js, "core.js: 인코딩 자동 감지 + EUC-KR 디코딩")
    check("compareValues" in core_js and "parseNumberLoose" in core_js and "parseDateLoose" in core_js, "core.js: 숫자·날짜·자연 정렬 비교기")
    check("MAX_PREVIEW_ROWS = 100" in core_js, "core.js: 미리보기 최대 100행 상수")
    check("50 * 1024 * 1024" in core_js, "core.js: 파일당 최대 50MB 제한")
    check("contact@modudot.com" in index and "contact@modudot.com" in (ROOT / "about.html").read_text(encoding="utf-8"), "공개 문의 메일 = contact@modudot.com")

    print("== 결과 공유 (share.js) ==")
    share_js = (ROOT / "share.js").read_text(encoding="utf-8")
    check("navigator.share" in share_js and "navigator.clipboard" in share_js, "share.js: Web Share API + 클립보드 대체")
    check("링크와 요약을 복사했어요" in share_js, "share.js: 데스크톱 복사 토스트 문구")
    check("fetch(" not in share_js and "XMLHttpRequest" not in share_js and "localStorage" not in share_js, "share.js: 네트워크·저장소 미사용")
    check(share_js.count(".value") == 0 and "innerHTML" not in share_js, "share.js: 입력값·HTML 주입 미사용")
    check(all(x not in share_js for x in ["tx-tbody", "tx-table", "repeat-list", "cat-chart", "file-input", "stat-total\"", "stat-total'"]),
          "share.js: 거래 내역·가맹점·금액 요소 미참조(건수만 사용)")
    ca_body = (ROOT / "card-analyzer.html").read_text(encoding="utf-8")
    check('data-share-tool="card-analyzer"' in ca_body and "</svg> 공유</button>" in ca_body, "card-analyzer: 공유 버튼(data-share-tool=card-analyzer)")
    check('<script src="./share.js?v=20" defer></script>' in ca_body, "card-analyzer: share.js?v=20 로드")
    css_share = (ROOT / "styles.css").read_text(encoding="utf-8")
    check(".share-toast {" in css_share and ".share-btn[hidden]" in css_share, "CSS: 공유 버튼·토스트 스타일")

    print("== 빈 기본값 (샘플 입력값 미리 채움 없음) ==")
    idx_s = (ROOT / "index.html").read_text(encoding="utf-8")
    m = re.search(r'<textarea[^>]*id="paste-input"[^>]*>(.*?)</textarea>', idx_s, re.S)
    check(m is not None and m.group(1).strip() == "" and "placeholder=" in m.group(0), "index #paste-input: 기본 빈 칸·placeholder 유지")
    check('<button type="button" class="btn" id="sample-btn">' in (ROOT / "card-analyzer.html").read_text(encoding="utf-8"), "card-analyzer: 샘플 불러오기 버튼 유지")

    print("== PWA (오프라인 캐시 · 개별 앱 설치 UI 없음) ==")
    check(not (ROOT / "manifest.json").exists(), "PWA: 개별 manifest.json 없음")
    check(all((ROOT / f).is_file() for f in ["icon-192.png", "icon-512.png", "icon-maskable-192.png", "icon-maskable-512.png", "apple-touch-icon.png"]), "PWA: 아이콘·파비콘 파일 유지")
    sw_js = (ROOT / "sw.js").read_text(encoding="utf-8") if (ROOT / "sw.js").is_file() else ""
    check("const VERSION = 'v20';" in sw_js, "PWA sw.js: VERSION v20")
    pwa_core = re.findall(r"'\./[^']*'", sw_js.split("const CORE = [")[1].split("];")[0]) if "const CORE = [" in sw_js else []
    check(len(pwa_core) >= 10 and all(c == "'./'" or (ROOT / c.strip("'").split("?")[0].lstrip("./")).exists() for c in pwa_core),
          f"PWA sw.js: 프리캐시 CORE {len(pwa_core)}개 모두 로컬 파일 존재")
    check("'./styles.css?v=20'" in pwa_core and "'./app.js?v=20'" in pwa_core and "'./pwa.js?v=20'" in pwa_core,
          "PWA sw.js: CORE CSS·JS ?v=20 버전 일치")
    check("'./card-analyzer.html'" in pwa_core and "'./card-core.js?v=20'" in pwa_core and "'./card-analyzer.js?v=20'" in pwa_core,
          "PWA sw.js: CORE에 카드 명세서 소비 해부기(card-analyzer.html·card-core.js·card-analyzer.js) 포함")
    check("'./share.js?v=20'" in pwa_core, "PWA sw.js: CORE에 share.js?v=20 포함")
    check("request.destination === 'style'" in sw_js and "request.destination === 'script'" in sw_js and "isCode" in sw_js,
          "PWA sw.js: CSS·JS network-first")
    check("'./guide-euckr.html'" in pwa_core, "PWA sw.js: 프리캐시 CORE에 guide-euckr.html 포함")
    check("./manifest.json" not in sw_js and "manifest.json" not in sw_js.split("const CORE = [")[1].split("];")[0],
          "PWA sw.js: 프리캐시에 manifest.json 없음")
    check("skipWaiting" in sw_js and "clients.claim" in sw_js and "caches.delete" in sw_js,
          "PWA sw.js: skipWaiting·clients.claim·옛 캐시 삭제")
    pwa_js = (ROOT / "pwa.js").read_text(encoding="utf-8") if (ROOT / "pwa.js").is_file() else ""
    check("serviceWorker.register" in pwa_js and "sw.js" in pwa_js and "innerHTML" not in pwa_js,
          "PWA pwa.js: 서비스 워커 등록 전용·innerHTML 미사용")
    check("navMobileToggle" in pwa_js and "https://modudot.com/install" in pwa_js
          and "pwaInstallBtn" not in pwa_js and "beforeinstallprompt" not in pwa_js and "pwaInstallBar" not in pwa_js,
          "PWA pwa.js: 모바일 메뉴 로직 · 옛 설치 버튼/팝업 로직 제거(설치 링크는 /install) ")
    for pname in ['index.html', 'card-analyzer.html', 'diff-merge.html', 'merge-split.html', 'mask-sheet.html', 'guide-euckr.html', 'about.html', 'privacy.html', 'terms.html']:
        body = (ROOT / pname).read_text(encoding="utf-8")
        check(not ('rel="manifest"' in body or 'apple-mobile-web-app' in body or 'pwaInstallBar' in body
                   or 'pwa-install-bar' in body),
              f"PWA {pname}: 개별 manifest·설치 바 없음")
        check(body.count('class="pwa-install-btn" href="https://modudot.com/install"') == 1
              and 'id="pwaInstallBtn"' not in body and 'id="pwaInstallTip"' not in body,
              f"PWA {pname}: 헤더 설치 링크 1개(/install)·옛 숨김 버튼/안내 패널 제거")
        check('<link rel="apple-touch-icon" href="./apple-touch-icon.png">' in body
              and '<script src="./pwa.js?v=20" defer></script>' in body,
              f"PWA {pname}: apple 아이콘·pwa.js?v=20 연결 유지")

    # 통일 헤더: 모두닷 홈과 같은 유리 네이비 1줄 (기존 2단 헤더 제거)
    css = (ROOT / "styles.css").read_text(encoding="utf-8")
    hs = css.index(".site-header {")
    he = css.index(".brand-text {", hs)
    head_css = css[hs:he]
    check(all(need in head_css for need in ["background: rgba(11, 37, 69, 0.92);", "backdrop-filter: saturate(140%) blur(14px);",
                                             "border-bottom: 1px solid rgba(255, 255, 255, 0.10);", "min-height: 60px;"]),
          "통일 헤더: 유리 네이비 rgba(11,37,69,.92) · blur(14px) · hairline · 60px")
    check(".header-inner { min-height: 54px;" in css and ".site-nav a.nav-link { display: none; }" in css,
          "모바일 헤더 54px · 가이드/소개 숨김 · ≡ 시트")
    check(".modudot-bar" not in css and ".modudot-toggle" not in css and "modudot-bar" not in css,
          "옛 2단 헤더 CSS 제거")
    check("radial-gradient" not in css and "linear-gradient(180deg" not in css and "linear-gradient(160deg" not in css,
          "히어로·버튼 그라데이션 제거")
    check(".hero {\n  background: #0b2545;" in css and ".page-head {\n  background: #0b2545;" in css,
          "히어로·페이지 상단 단색 #0b2545")
    check(".nav-menu {" in css and ".modudot-menu-group {" in css and ".modudot-menu-title {" in css and "min-width: 224px" in css,
          "전체 도구 3그룹 드롭다운(.modudot-menu-group·.modudot-menu-title)")
    check(".pwa-install-btn {" in css and "height: 32px" in css and "text-decoration: none;" in css and ".pwa-install-tip {" not in css,
          "설치 링크 32px 유리 hairline · 밑줄 없음 · 옛 안내 패널 CSS 제거")
    check("#tool, #guide, #faq { scroll-margin-top: 76px; }" in css, "앵커 섹션 scroll-margin-top 76px")
    check(".encoding-hint {" in css and ".preview-table td.has-newline { white-space: pre-wrap;" in css,
          "인코딩 깨짐 힌트 · 셀 내부 줄바꿈 pre-wrap 스타일")
    check('© 2027' in (ROOT / 'index.html').read_text(encoding='utf-8') and '© 2026' not in css,
          "푸터 © 2027")
    check(".nav-mobile-toggle {" in css and ".nav-more-menu {" in css and "min-height: 54px;" in css, "모바일 ≡ 시트 스타일")
    check(".faq-more > summary" in css and ".faq-more-list {" in css, "FAQ 더보기 접기 CSS(.faq-more) 존재")
    stale_files = [f.name for f in list(ROOT.glob("*.html")) + list(ROOT.glob("*.css")) + list(ROOT.glob("*.js")) if FORBIDDEN_EMAIL_PART in f.read_text(encoding="utf-8")]
    check(not stale_files, f"개인 이메일 문자열 0건 {stale_files}")
    old_year = [f.name for f in list(ROOT.glob("*.html")) if '© 2026' in f.read_text(encoding="utf-8")]
    check(not old_year, f"© 2026 잔존 없음 {old_year}")
    check('id="encoding-hint"' in (ROOT / 'index.html').read_text(encoding='utf-8'), "인코딩 깨짐 힌트 요소 존재")
    app_src = (ROOT / 'app.js').read_text(encoding='utf-8')
    check('looksLikeMojibake' in app_src and 'xlsxCellValue' in app_src and 'has-newline' in app_src,
          "app.js: CP949 오탐 힌트·XLSX 숫자 타입 보존·셀 줄바꿈 표시")
    core_src = (ROOT / 'core.js').read_text(encoding='utf-8')
    check('looksLikeMojibake' in core_src, "core.js: looksLikeMojibake 공개")

    print("== 광고 슬롯 예약 (정책 3종 제외) · 최종 검토일 ==")
    css_all = (ROOT / "styles.css").read_text(encoding="utf-8")
    check(".ad-slot { margin: 28px 0; }" in css_all, "CSS: .ad-slot 간격 28px")
    check(".ad-slot:empty { display: none; }" in css_all, "CSS: 승인 전 빈 슬롯(:empty) 완전 숨김")
    check(".ad-slot:not(:empty) {" in css_all and "min-height: 90px;" in css_all, "CSS: 승인 후 광고 삽입 시 min-height 90px")
    check('content: "광고";' in css_all and ".ad-slot:not(:empty)::before {" in css_all, "CSS: 승인 후 상단 '광고' 라벨(::before)")
    check("@media print { .ad-slot { display: none !important; } }" in css_all, "CSS: 인쇄 시 광고 숨김")
    ad_expect = {
        "index.html": ["index-top", "index-bottom"],
        "guide-euckr.html": ["guide-euckr-top", "guide-euckr-mid"],
        "card-analyzer.html": ["card-analyzer-top", "card-analyzer-after-result", "card-analyzer-bottom"],
        "diff-merge.html": ["diff-merge-top", "diff-merge-after-result", "diff-merge-bottom"],
        "merge-split.html": ["merge-split-top", "merge-split-after-result", "merge-split-bottom"],
        "mask-sheet.html": ["mask-sheet-top", "mask-sheet-after-result", "mask-sheet-bottom"],
    }
    for fname, slots in ad_expect.items():
        body = (ROOT / fname).read_text(encoding="utf-8")
        found = re.findall(r'<div class="ad-slot" data-ad-slot="([^"]+)" aria-hidden="true"></div>', body)
        check(found == slots, f"{fname}: 표준 .ad-slot 컨테이너 {len(slots)}개 {found}")
        check(all(('data-ad-slot="%s"' % s) in body for s in slots) and body.count('class="ad-slot"') == len(slots),
              f"{fname}: 광고 슬롯은 전부 빈 컨테이너(승인 전 내용 0)")
        check(body.count('adsbygoogle') >= 0 and '<script async src="https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=ca-pub-3354868182171200"' in body,
              f"{fname}: AdSense 스크립트 유지")
    for fname in ["about.html", "privacy.html", "terms.html"]:
        body = (ROOT / fname).read_text(encoding="utf-8")
        check('class="ad-slot"' not in body and 'data-ad-slot' not in body, f"{fname}: 정책 페이지에는 광고 슬롯 없음")
    for fname in ["index.html", "card-analyzer.html", "diff-merge.html", "merge-split.html", "mask-sheet.html", "guide-euckr.html", "about.html", "privacy.html", "terms.html"]:
        body = (ROOT / fname).read_text(encoding="utf-8")
        foot = body[body.index('<footer'):]
        check(foot.count('최종 검토일 2027-01-03') == 1, f"{fname}: 푸터에 '최종 검토일 2027-01-03' 1회")
    idx_body = (ROOT / "index.html").read_text(encoding="utf-8")
    check('href="./card-analyzer.html"' in idx_body, "index → card-analyzer.html 링크")
    gd_body = (ROOT / "guide-euckr.html").read_text(encoding="utf-8")
    check('href="./card-analyzer.html"' in gd_body, "guide-euckr → card-analyzer.html 링크")
    for fname in ["index.html", "card-analyzer.html", "diff-merge.html", "merge-split.html", "mask-sheet.html", "guide-euckr.html", "about.html", "privacy.html", "terms.html"]:
        body = (ROOT / fname).read_text(encoding="utf-8")
        menu = re.search(r'<div class="nav-more-menu" id="site-menu">(.*?)</div>', body, re.S)
        check(menu is not None and 'href="./card-analyzer.html"' in menu.group(1), f"{fname}: 메뉴(≡ 시트)에 카드 명세서 소비 해부기 링크")

    print("== card-analyzer.html 카드 명세서 소비 해부기 ==")
    ca = (ROOT / "card-analyzer.html").read_text(encoding="utf-8")
    check('<html lang="ko">' in ca and 'name="viewport"' in ca, "card: 한국어 문서 + viewport")
    check('<meta http-equiv="Content-Security-Policy"' in ca, "card: CSP meta 태그")
    mca = re.search(r'<meta http-equiv="Content-Security-Policy" content="([^"]+)"', ca)
    cacsp = mca.group(1) if mca else ""
    check("default-src 'self'" in cacsp and "object-src 'none'" in cacsp and "base-uri 'self'" in cacsp and "unsafe-eval" not in cacsp, "card: CSP 기본 지시어")
    check("script-src 'self'" in cacsp and "pagead2.googlesyndication.com" in cacsp, "card: CSP script-src 로컬 + AdSense")
    check('name="naver-site-verification"' not in ca, "card: 네이버 소유확인 메타는 index.html에만 유지")
    check('href="https://sheettool.modudot.com/card-analyzer.html"' in ca, "card: canonical")
    check('<link rel="canonical" href="https://sheettool.modudot.com/card-analyzer.html">' in ca, "card: canonical URL 정확")
    for prop in ["og:type", "og:site_name", "og:title", "og:description", "og:url", "og:locale"]:
        check(f'property="{prop}"' in ca, f"card: {prop} 메타")
    check('property="og:url" content="https://sheettool.modudot.com/card-analyzer.html"' in ca, "card: og:url 일치")
    check('name="twitter:card"' in ca, "card: twitter:card 메타")
    check("100% 브라우저 처리" in ca and "카드 명세서" in ca, "card: title에 100% 브라우저 처리·카드 명세서 표기")
    check("EUC-KR" in ca and "CP949" in ca and ".xlsx" in ca and ".tsv" in ca and ".csv" in ca, "card: EUC-KR/CP949·CSV·TSV·XLSX 안내")
    check("서버 전송 0바이트" in ca and "100% 기기 내부 처리" in ca or "서버 전송 0바이트" in ca, "card: 로컬 보안 배지(서버 전송 0바이트)")
    check("100% 기기 내부 처리 — 파일이 서버로 전송되지 않습니다" in ca or "서버 전송 0바이트 — 카드 명세서 파일이 기기 밖으로 나가지 않습니다" in ca, "card: 히어로 로컬 보안 배지")
    ca_srcs = re.findall(r'<script[^>]+src="([^"]+)"', ca)
    check(all(s.startswith("https://pagead2.googlesyndication.com/") or s.startswith("./") for s in ca_srcs), f"card: 외부 스크립트는 AdSense뿐 ({ca_srcs})")
    check([s for s in ca_srcs if s.startswith("./")] == ["./vendor/xlsx.full.min.js?v=20", "./core.js?v=20", "./card-core.js?v=20", "./card-analyzer.js?v=20", "./share.js?v=20", "./pwa.js?v=20"],
          "card: 로컬 스크립트 순서 xlsx → core → card-core → card-analyzer → share → pwa · ?v=20")
    check('<link rel="stylesheet" href="./styles.css?v=20">' in ca, "card: styles.css?v=20")
    for cdn in ["cdn.jsdelivr.net", "unpkg.com", "cdnjs", "cdn.sheetjs.com", "chart.js", "cdn"]:
        check(cdn not in ca.lower(), f"card: {cdn} 없음(외부 차트 라이브러리 미사용)")
    for dom_id in ["dropzone", "pick-btn", "file-input", "sample-btn", "file-alert", "file-info", "file-name",
                   "file-format", "file-encoding", "file-rows", "encoding-hint", "encoding-select", "opt-header",
                   "map-date", "map-merchant", "map-amount", "map-type", "threshold", "threshold-hint",
                   "result-summary", "result-empty", "result-area", "stat-total", "stat-ordinary", "stat-big",
                   "stat-fixed", "stat-repeat", "stat-average", "cat-chart", "chart-caption", "repeat-list",
                   "repeat-list-wrap", "repeat-empty", "repeat-note", "tx-table", "tx-tbody", "tx-caption",
                   "download-btn", "reset-btn", "action-status"]:
        check(f'id="{dom_id}"' in ca, f"card: #{dom_id}")
    fi_ca = re.search(r'<input type="file" id="file-input"[^>]*>', ca)
    check(fi_ca is not None and all(ext in fi_ca.group(0) for ext in [".csv", ".tsv", ".xlsx"]), "card: 파일 입력 accept .csv .tsv .xlsx")
    enc_ca = re.search(r'<select id="encoding-select">(.*?)</select>', ca, re.S)
    check(enc_ca is not None and [v for v in re.findall(r'value="([^"]+)"', enc_ca.group(1))] == ["auto", "utf-8", "euc-kr"],
          "card: 인코딩 선택 자동 감지 · UTF-8 · EUC-KR(CP949)")
    check('id="opt-header" checked' in ca and 'id="threshold" value="150000"' in ca, "card: 헤더 기본 켜짐 · 큰 지출 기본 기준 150,000원")
    check('for="map-date"' in ca and 'for="map-merchant"' in ca and 'for="map-amount"' in ca and 'for="map-type"' in ca, "card: 열 매핑 수동 보정 드롭다운 4종")
    check("localStorage" not in ca and "sessionStorage" not in ca, "card: 브라우저 저장소 사용 없음(HTML)")
    ca_ld = re.findall(r'<script type="application/ld\+json">(.*?)</script>', ca, re.S)
    check(len(ca_ld) == 1, "card: JSON-LD 스크립트 1개")
    cald = json.loads(ca_ld[0])
    cagraph = cald.get("@graph", [])
    catypes = [x.get("@type") for x in cagraph]
    check("WebApplication" in catypes and "BreadcrumbList" in catypes and "FAQPage" in catypes, "card: JSON-LD WebApplication·BreadcrumbList·FAQPage")
    caapp = next(x for x in cagraph if x.get("@type") == "WebApplication")
    check(caapp.get("url") == "https://sheettool.modudot.com/card-analyzer.html" and caapp.get("offers", {}).get("price") == "0", "card: WebApplication url·무료 Offer")
    cafaq = next(x for x in cagraph if x.get("@type") == "FAQPage")
    caqs = cafaq["mainEntity"]
    check(len(caqs) >= 6, f"card: FAQPage 질문 {len(caqs)}개 (≥6)")
    cavisible = re.findall(r'<details class="faq-item">\s*<summary>(.*?)</summary>\s*<div class="faq-a"><p>(.*?)</p></div>', ca, re.S)
    check(len(cavisible) == len(caqs), f"card: 화면 FAQ 개수 == JSON-LD ({len(cavisible)}/{len(caqs)})")
    camatch = True
    for (vq, va), lq in zip(cavisible, caqs):
        if norm(vq) != lq["name"].strip() or norm(va) != lq["acceptedAnswer"]["text"].strip():
            camatch = False
            print("    불일치:", norm(vq)[:40], "|", lq["name"][:40])
    check(camatch, "card: 화면 FAQ 문구 == FAQPage JSON-LD 문구")
    caguide = re.search(r'<section[^>]+id="guide".*?</section>', ca, re.S)
    cafaqs = re.search(r'<section[^>]+id="faq".*?</section>', ca, re.S)
    catext = norm((caguide.group(0) if caguide else "") + " " + (cafaqs.group(0) if cafaqs else ""))
    cakorean = len(re.sub(r"\s+", "", catext))
    check(cakorean >= 1500, f"card: 가이드+FAQ 본문 분량 {cakorean}자 (≥1,500)")
    for label in ["고정비", "식비/카페/편의점", "교통/주유", "쇼핑/의류", "일회성 큰 지출", "반복 결제/구독 의심"]:
        check(label in ca, f"card: 분류 이름 '{label}' 안내")
    check('ca-rules' in ca and ca.count('<table>') == 1 and '<table>' in ca, "card: 자동 분류 기준표")
    carel = re.search(r'<section[^>]+id="related".*?</section>', ca, re.S)
    check(carel is not None and carel.group(0).count('class="related-card"') >= 5, "card: 함께 쓰면 좋은 도구 카드 ≥5")
    check(carel is not None and 'href="./index.html"' in carel.group(0) and 'href="./guide-euckr.html"' in carel.group(0), "card: 관련 카드에 엑셀·CSV 변환기·가이드 링크")
    ca_html = re.search(r'<main id="main">.*?</main>', ca, re.S).group(0)
    order_slots = [ca_html.index('data-ad-slot="card-analyzer-top"'), ca_html.index('id="download-btn"'), ca_html.index('data-ad-slot="card-analyzer-after-result"'), ca_html.index('id="related"'), ca_html.index('data-ad-slot="card-analyzer-bottom"')]
    check(order_slots == sorted(order_slots), "card: 광고 슬롯 위치 — top(도구 위) → after-result(다운로드 뒤) → bottom(관련 도구 뒤)")

    cc_js = (ROOT / "card-core.js").read_text(encoding="utf-8")
    ca_js = (ROOT / "card-analyzer.js").read_text(encoding="utf-8")
    for f, js in [("card-core.js", cc_js), ("card-analyzer.js", ca_js)]:
        check(not re.search(r"innerHTML|outerHTML|insertAdjacentHTML|document\.write", js), f"{f}: HTML 주입 API 미사용")
        check("eval(" not in js and "new Function" not in js, f"{f}: eval/new Function 없음")
        check("fetch(" not in js and "XMLHttpRequest" not in js and "sendBeacon" not in js and "WebSocket" not in js, f"{f}: 네트워크 전송 API 없음")
        check("localStorage" not in js and "sessionStorage" not in js and "indexedDB" not in js, f"{f}: 브라우저 저장소 미사용")
    check("FormData" not in ca_js and "FormData" not in cc_js, "card: FormData 업로드 없음")
    check("textContent" in ca_js and "createElement" in ca_js and ca_js.count("textContent") >= 10, "card-analyzer.js: createElement + textContent 전용")
    check("XLSX.read(bytes, { type: 'array', cellDates: true })" in ca_js, "card-analyzer.js: XLSX는 type array로만 읽음")
    check("sheet_to_html" not in ca_js and "table_to_book" not in ca_js, "card-analyzer.js: SheetJS DOM/HTML 표 함수 미사용")
    check("decodeBytes" in ca_js and "detectDelimiter" in ca_js and "parseDelimited" in ca_js, "card-analyzer.js: SheetCore 인코딩 감지·구분자·파서 재사용")
    check("default-src" not in ca_js and "https://" not in ca_js.replace("https://github.com", ""), "card-analyzer.js: 외부 주소로 요청하지 않음")
    for fn in ["parseAmount", "parseDateValue", "detectHeaderRow", "autoMap", "analyze", "toResultRows", "findRepeatedGroups", "cycleLabel", "hasKeyword"]:
        check(f"function {fn}(" in cc_js, f"card-core.js: {fn}()")
    check("root.CardCore = api;" in cc_js, "card-core.js: window.CardCore 노출")
    check("DEFAULT_THRESHOLD = 150000" in cc_js and "AVG_MULTIPLIER = 3" in cc_js, "card-core.js: 기본 임계값 15만 원 · 평균 3배 규칙")
    check("SIMILAR_RATE = 0.03" in cc_js and "SIMILAR_FLOOR = 500" in cc_js, "card-core.js: 반복 결제 비슷한 금액 ±3%·±500원")
    check("SAMPLE_CSV" in cc_js and "SAMPLE_NAME" in cc_js, "card-core.js: 내장 샘플 명세서")
    check('class="ca-bars"' in ca and ".ca-bar-row {" in css_all and ".ca-bar-fill.c-fixed" in css_all and ".ca-bar-fill.c-big" in css_all,
          "card: 순수 CSS 막대 차트 스타일(.ca-bar-*)")
    check(".ca-security {" in css_all and ".ca-sample-bar {" in css_all and ".ca-repeat-list {" in css_all, "card: 로컬 보안 배지·샘플 바·반복 목록 CSS")
    check("chart.js" not in css_all.lower() and "@import" not in css_all, "CSS: 외부 차트 라이브러리·@import 없음")
    nbvs = (ROOT / "index.html").read_text(encoding="utf-8").count('name="naver-site-verification"')
    check(nbvs == 1, "index: naver-site-verification 메타 유지(1회)")
    sw_txt = (ROOT / "sw.js").read_text(encoding="utf-8")
    check("request.destination === 'style'" in sw_txt and "request.mode === 'navigate'" in sw_txt, "sw.js: HTML·CSS·JS network-first 유지")

    print("== 신규 시트 도구 3종 (diff-merge · merge-split · mask-sheet) ==")
    new_pages = {
        "diff-merge.html": {
            "js": ["./vendor/xlsx.full.min.js?v=20", "./core.js?v=20", "./diff-core.js?v=20", "./diff-merge.js?v=20", "./pwa.js?v=20"],
            "title": "100% 브라우저 처리",
            "ids": ["drop-a", "drop-b", "pick-a", "pick-b", "file-a", "file-b", "info-a", "info-b", "name-a", "name-b",
                    "fmt-a", "fmt-b", "enc-a", "enc-b", "rows-a", "rows-b", "file-alert", "sample-btn", "encoding-select",
                    "opt-header", "key-a", "key-b", "reset-btn", "result-empty", "result-area", "result-summary",
                    "stat-added", "stat-removed", "stat-changed", "stat-same", "stat-cells", "diff-notes",
                    "diff-thead", "diff-tbody", "diff-caption", "changes-empty", "changes-wrap", "changes-list",
                    "changes-caption", "download-csv", "download-xlsx", "status"],
            "min_faq": 6,
            "extra": ["추가", "삭제", "변경", "동일", "EUC-KR", "CP949", "VLOOKUP", "서버 전송 0바이트"],
        },
        "merge-split.html": {
            "js": ["./vendor/xlsx.full.min.js?v=20", "./core.js?v=20", "./merge-core.js?v=20", "./merge-split.js?v=20", "./pwa.js?v=20"],
            "title": "100% 브라우저 처리",
            "ids": ["mode-merge", "mode-split", "panel-merge", "panel-split", "merge-drop", "merge-pick", "merge-files",
                    "merge-alert", "merge-list", "merge-sample", "encoding-select", "opt-header", "opt-source",
                    "merge-format", "merge-reset", "merge-download", "merge-status", "merge-empty", "merge-result",
                    "merge-summary", "stat-files", "stat-rows", "stat-cols", "stat-source-rows", "merge-thead",
                    "merge-tbody", "merge-caption", "split-drop", "split-pick", "split-file", "split-alert",
                    "split-info", "split-name", "split-sheets-count", "split-size", "sheet-list", "split-empty",
                    "split-result", "stat-sheet-count", "stat-sheet-selected", "stat-sheet-rows", "stat-sheet-cols",
                    "split-download", "split-reset", "split-sample", "split-status", "split-caption"],
            "min_faq": 6,
            "extra": ["최대 20개", "출처 파일명", "ZIP", "EUC-KR", "CP949", "서버 전송 0바이트"],
        },
        "mask-sheet.html": {
            "js": ["./vendor/xlsx.full.min.js?v=20", "./core.js?v=20", "./mask-core.js?v=20", "./mask-sheet.js?v=20", "./pwa.js?v=20"],
            "title": "100% 브라우저 처리",
            "ids": ["dropzone", "pick-btn", "file-input", "sample-btn", "file-alert", "file-info", "file-name",
                    "file-size", "file-format", "file-encoding", "file-rows", "encoding-select", "opt-header",
                    "reset-btn", "result-empty", "result-area", "result-summary", "stat-cells", "stat-cols", "stat-rows",
                    "type-phone", "type-email", "type-rrn", "type-card", "type-account", "col-config-wrap", "col-config",
                    "compare-empty", "compare-list", "compare-caption", "mask-thead", "mask-tbody", "mask-caption",
                    "download-csv", "download-xlsx", "status"],
            "min_faq": 6,
            "extra": ["010-****-5678", "ho***@example.com", "990101-1******", "서버 전송 0바이트", "EUC-KR", "CP949"],
        },
    }
    for fname, spec in new_pages.items():
        body = (ROOT / fname).read_text(encoding="utf-8")
        check('<html lang="ko">' in body and 'name="viewport"' in body, f"{fname}: 한국어 문서 + viewport")
        check('<meta http-equiv="Content-Security-Policy"' in body, f"{fname}: CSP meta")
        check('name="google-adsense-account" content="ca-pub-3354868182171200"' in body, f"{fname}: AdSense 계정 메타")
        check("pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=ca-pub-3354868182171200" in body, f"{fname}: AdSense 스크립트")
        check(f'<link rel="canonical" href="https://sheettool.modudot.com/{fname}">' in body, f"{fname}: canonical URL")
        check(f'property="og:url" content="https://sheettool.modudot.com/{fname}"' in body, f"{fname}: og:url 일치")
        for prop in ["og:type", "og:site_name", "og:title", "og:description", "og:locale"]:
            check(f'property="{prop}"' in body, f"{fname}: {prop} 메타")
        check('name="twitter:card"' in body, f"{fname}: twitter:card")
        check(spec["title"] in body, f"{fname}: title에 100% 브라우저 처리 표기")
        check('name="naver-site-verification"' not in body, f"{fname}: 네이버 소유확인은 index.html에만")
        srcs = re.findall(r'<script[^>]+src="([^"]+)"', body)
        check(all(s.startswith("https://pagead2.googlesyndication.com/") or s.startswith("./") for s in srcs), f"{fname}: 외부 스크립트는 AdSense뿐")
        check([s for s in srcs if s.startswith("./")] == spec["js"], f"{fname}: 로컬 스크립트 순서 {[s for s in srcs if s.startswith('./')]}")
        check('<link rel="stylesheet" href="./styles.css?v=20">' in body, f"{fname}: styles.css?v=20")
        for cdn in ["cdn.jsdelivr.net", "unpkg.com", "cdnjs", "cdn.sheetjs.com", "jszip", "cdn"]:
            check(cdn not in body.lower(), f"{fname}: 외부 CDN({cdn}) 없음")
        for dom_id in spec["ids"]:
            check(f'id="{dom_id}"' in body, f"{fname}: #{dom_id}")
        for word in spec["extra"]:
            check(word in body, f"{fname}: '{word}' 안내")
        check("localStorage" not in body and "sessionStorage" not in body, f"{fname}: 브라우저 저장소 사용 없음(HTML)")
        check("서버 전송 0바이트" in body and "기기 밖으로 나가지 않습니다" in body, f"{fname}: 히어로 로컬 보안 배지")
        lds = re.findall(r'<script type="application/ld\+json">(.*?)</script>', body, re.S)
        check(len(lds) == 1, f"{fname}: JSON-LD 1개")
        ld_obj = json.loads(lds[0])
        graph = ld_obj.get("@graph", [])
        types = [g.get("@type") for g in graph]
        check("WebApplication" in types and "BreadcrumbList" in types and "FAQPage" in types, f"{fname}: JSON-LD WebApplication·BreadcrumbList·FAQPage")
        app = next(g for g in graph if g.get("@type") == "WebApplication")
        check(app.get("url") == f"https://sheettool.modudot.com/{fname}" and app.get("offers", {}).get("price") == "0", f"{fname}: WebApplication url·무료 Offer")
        faq_ld = next(g for g in graph if g.get("@type") == "FAQPage")
        qs = faq_ld["mainEntity"]
        check(len(qs) >= spec["min_faq"], f"{fname}: FAQPage 질문 {len(qs)}개 (≥{spec['min_faq']})")
        check(all(q["acceptedAnswer"]["text"].strip() for q in qs), f"{fname}: FAQ 답변 비어 있지 않음")
        visible = re.findall(r'<details class="faq-item">\s*<summary>(.*?)</summary>\s*<div class="faq-a"><p>(.*?)</p></div>', body, re.S)
        check(len(visible) == len(qs), f"{fname}: 화면 FAQ 개수 == JSON-LD ({len(visible)}/{len(qs)})")
        ok_match = True
        for (vq, va), lq in zip(visible, qs):
            if norm(vq) != lq["name"].strip() or norm(va) != lq["acceptedAnswer"]["text"].strip():
                ok_match = False
                print("    불일치:", norm(vq)[:40], "|", lq["name"][:40])
        check(ok_match, f"{fname}: 화면 FAQ 문구 == FAQPage JSON-LD 문구")
        gsec = re.search(r'<section[^>]+id="guide".*?</section>', body, re.S)
        fsec = re.search(r'<section[^>]+id="faq".*?</section>', body, re.S)
        text_all = norm((gsec.group(0) if gsec else "") + " " + (fsec.group(0) if fsec else ""))
        kchars = len(re.sub(r"\s+", "", text_all))
        check(kchars >= 1500, f"{fname}: 가이드+FAQ 본문 분량 {kchars}자 (≥1,500)")
        check('class="guide-grid"' in body and body.count('class="guide-card"') >= 4, f"{fname}: 가이드 카드 4개 이상")
        check('<table>' in body and 'ca-rules' in body, f"{fname}: 기준표")
        rel = re.search(r'<section[^>]+id="related".*?</section>', body, re.S)
        check(rel is not None and rel.group(0).count('class="related-card"') >= 5, f"{fname}: 함께 쓰면 좋은 도구 카드 ≥5")
        check(rel is not None and 'href="./index.html"' in rel.group(0) and 'href="https://modudot.com/tools"' in rel.group(0), f"{fname}: 관련 카드에 변환기·전체 도구 링크")
        check('https://www.law.go.kr/' in body and 'https://www.pipc.go.kr/' in body, f"{fname}: 개인정보보호법·개인정보보호위원회 공식 출처 링크")
        others = [h for h in ["diff-merge.html", "merge-split.html", "mask-sheet.html"] if h != fname]
        check(all(('href="./%s"' % h) in body for h in others), f"{fname}: 나머지 신규 도구 내부 링크")
        check('href="./card-analyzer.html"' in body and 'href="./guide-euckr.html"' in body, f"{fname}: 기존 도구·가이드 내부 링크")
        mbody = re.search(r'<main id="main">.*?</main>', body, re.S).group(0)
        slots = re.findall(r'<div class="ad-slot" data-ad-slot="([^"]+)" aria-hidden="true"></div>', mbody)
        base = fname.replace('.html', '')
        check(slots == [base + "-top", base + "-after-result", base + "-bottom"], f"{fname}: 광고 슬롯 3개(빈 컨테이너) {slots}")
        order_ad = [mbody.index('data-ad-slot="%s-top"' % base), mbody.index('id="tool"'), mbody.index('id="download-csv"' if fname != "merge-split.html" else 'id="merge-download"'),
                    mbody.index('data-ad-slot="%s-after-result"' % base), mbody.index('id="related"'), mbody.index('data-ad-slot="%s-bottom"' % base)]
        check(order_ad == sorted(order_ad), f"{fname}: 광고 슬롯 위치 — top(도구 위) → after-result(도구 뒤) → bottom(관련 도구 뒤)")
        foot = body[body.index('<footer'):]
        check(foot.count('최종 검토일 2027-01-03') == 1, f"{fname}: 푸터 최종 검토일 2027-01-03")

    # JS 위생 — 신규 6개 파일
    for f in ["diff-core.js", "diff-merge.js", "merge-core.js", "merge-split.js", "mask-core.js", "mask-sheet.js"]:
        js = (ROOT / f).read_text(encoding="utf-8")
        check(not re.search(r"innerHTML|outerHTML|insertAdjacentHTML|document\.write", js), f"{f}: HTML 주입 API 미사용")
        check("eval(" not in js and "new Function" not in js, f"{f}: eval/new Function 없음")
        check("fetch(" not in js and "XMLHttpRequest" not in js and "sendBeacon" not in js and "WebSocket" not in js, f"{f}: 네트워크 전송 API 없음")
        check("localStorage" not in js and "sessionStorage" not in js and "indexedDB" not in js, f"{f}: 브라우저 저장소 미사용")
        check("FormData" not in js, f"{f}: FormData 업로드 없음")
        check("https://" not in js.replace("https://github.com", ""), f"{f}: 외부 주소 없음")
    for f, core_name in [("diff-merge.js", "DiffCore"), ("merge-split.js", "MergeCore"), ("mask-sheet.js", "MaskCore")]:
        js = (ROOT / f).read_text(encoding="utf-8")
        check("textContent" in js and "createElement" in js and js.count("textContent") >= 8, f"{f}: createElement + textContent 전용")
        check(core_name in js, f"{f}: {core_name} 전역 모듈 연결")
        check("XLSX.read(bytes, { type: 'array', cellDates: true })" in js, f"{f}: XLSX는 type array로 읽음")
        check("sheet_to_html" not in js and "table_to_book" not in js, f"{f}: SheetJS DOM/HTML 표 함수 미사용")
    dm_js = (ROOT / "diff-merge.js").read_text(encoding="utf-8")
    check("decodeBytes" in dm_js and "detectDelimiter" in dm_js and "parseDelimited" in dm_js, "diff-merge.js: SheetCore 인코딩·구분자·파서 재사용")
    ms_js = (ROOT / "merge-split.js").read_text(encoding="utf-8")
    check("decodeBytes" in ms_js and "detectDelimiter" in ms_js and "parseDelimited" in ms_js, "merge-split.js: SheetCore 인코딩·구분자·파서 재사용")
    mk_js = (ROOT / "mask-sheet.js").read_text(encoding="utf-8")
    check("decodeBytes" in mk_js and "detectDelimiter" in mk_js and "parseDelimited" in mk_js, "mask-sheet.js: SheetCore 인코딩·구분자·파서 재사용")
    dc = (ROOT / "diff-core.js").read_text(encoding="utf-8")
    mc = (ROOT / "merge-core.js").read_text(encoding="utf-8")
    kc = (ROOT / "mask-core.js").read_text(encoding="utf-8")
    check("root.DiffCore = api;" in dc and "function diffTables(" in dc and "function toResultRows(" in dc and "function changedCellRows(" in dc, "diff-core.js: diffTables·toResultRows·changedCellRows·DiffCore 노출")
    check("root.MergeCore = api;" in mc and "function mergeTables(" in mc and "function makeZip(" in mc and "function sheetCsvNames(" in mc, "merge-core.js: mergeTables·makeZip·sheetCsvNames·MergeCore 노출")
    check("root.MaskCore = api;" in kc and "function detectType(" in kc and "function applyMask(" in kc and "function maskValue(" in kc, "mask-core.js: detectType·applyMask·maskValue·MaskCore 노출")
    check("MAX_FILES = 20" in mc and "MAX_FILE_BYTES" in mc, "merge-core.js: 최대 20개·용량 제한 상수")
    check("0x04034b50" in mc and "0x02014b50" in mc and "0x06054b50" in mc, "merge-core.js: ZIP 로컬 헤더·중앙 디렉터리·종료 레코드")
    check("MAX_FILE_BYTES = 10 * 1024 * 1024" in dc and "MAX_ROWS = 20000" in dc and "MAX_FILE_BYTES = 10 * 1024 * 1024" in kc, "diff·mask 코어: 10MB·20,000행 제한")
    for key in ["rrn", "card", "phone", "email", "account"]:
        check(("'%s'" % key) in kc and ('id="type-%s"' % key) in (ROOT / "mask-sheet.html").read_text(encoding="utf-8"), f"mask-core: 유형 {key} 정의·페이지 안내")
    check('id="opt-source"' in (ROOT / "merge-split.html").read_text(encoding="utf-8") and 'id="opt-source">' not in (ROOT / "merge-split.html").read_text(encoding="utf-8") or 'id="opt-source"' in (ROOT / "merge-split.html").read_text(encoding="utf-8"), "merge-split: 출처 파일명 열 옵션 체크박스(기본 꺼짐)")
    check('<input type="checkbox" id="opt-source">' in (ROOT / "merge-split.html").read_text(encoding="utf-8"), "merge-split: 출처 파일명 열 기본 꺼짐(checked 없음)")
    check('id="merge-files"' in (ROOT / "merge-split.html").read_text(encoding="utf-8") and " multiple hidden>" in (ROOT / "merge-split.html").read_text(encoding="utf-8"), "merge-split: 다중 파일 입력(multiple)")
    sw2 = (ROOT / "sw.js").read_text(encoding="utf-8")
    for asset in ["'./diff-merge.html'", "'./merge-split.html'", "'./mask-sheet.html'", "'./diff-core.js?v=20'", "'./diff-merge.js?v=20'",
                  "'./merge-core.js?v=20'", "'./merge-split.js?v=20'", "'./mask-core.js?v=20'", "'./mask-sheet.js?v=20'"]:
        check(asset in sw2, f"sw.js: CORE에 {asset}")
    idx2 = (ROOT / "index.html").read_text(encoding="utf-8")
    for slug in ["diff-merge.html", "merge-split.html", "mask-sheet.html"]:
        check(idx2.count('href="./%s"' % slug) >= 2, f"index: {slug} 링크(홈 카드 + 내부 링크) 2곳 이상")
        check('class="tool-card" href="./%s"' % slug in idx2, f"index: {slug} 홈 도구 카드")
    for fname in ["index.html", "card-analyzer.html", "guide-euckr.html", "about.html", "privacy.html", "terms.html"]:
        b = (ROOT / fname).read_text(encoding="utf-8")
        menu2 = re.search(r'<div class="nav-more-menu" id="site-menu">(.*?)</div>', b, re.S)
        check(menu2 is not None and all(('href="./%s"' % slug) in menu2.group(1) for slug in ["diff-merge.html", "merge-split.html", "mask-sheet.html"]),
              f"{fname}: 메뉴(≡ 시트)에 신규 도구 3종 링크")
    css_new = (ROOT / "styles.css").read_text(encoding="utf-8")
    for cls in [".tool-cards {", ".tool-card {", ".diff-old {", ".diff-new {", ".dm-tabs {", ".ms-file-list {", ".ms-sheet-list {", ".mc-col-row {", ".mask-after {", ".dropzone.is-pair {"]:
        check(cls in css_new, f"styles.css: 신규 스타일 {cls}")
    check(".preview-table tbody td.mask-cell {" in css_new and "td.diff-cell.is-changed {" in css_new, "styles.css: 주황 하이라이트 셀 스타일")
    # 내장 예시는 허구 값만 사용(민감 패턴 0건)
    for f in ["diff-core.js", "merge-core.js", "mask-core.js"]:
        jsx = (ROOT / f).read_text(encoding="utf-8")
        for bad in ["@naver.com", "@gmail.com", "@daum.net", "@kakao.com"]:
            check(bad not in jsx, f"{f}: 내장 예시에 금지 값({bad}) 없음")

    print(f"\n결과: {checks - len(errors)}/{checks} 통과")
    if errors:
        print("실패 항목:")
        for e in errors:
            print(" -", e)
        sys.exit(1)


if __name__ == "__main__":
    main()
