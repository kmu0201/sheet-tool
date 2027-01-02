# 📊 엑셀·CSV 변환기 (sheet-tool)

`https://sheettool.modudot.com/` — 엑셀(XLSX)·CSV·TSV·JSON을 서버로 보내지 않고 **브라우저 안에서만** 변환하고, 빈 행·중복 행 제거·정렬·열 선택·검색을 처리하는 무료 정적 웹앱입니다. 더불어 카드 명세서를 자동 분류·차트·CSV로 정리하는 **카드 명세서 소비 해부기(`/card-analyzer.html`)**, 두 파일을 키로 대조하는 **두 표 비교(Diff)·키 병합(`/diff-merge.html`)**, 여러 파일 병합·시트 분리 **ZIP(`/merge-split.html`)**, 개인정보를 가리는 **자동 마스킹 정리기(`/mask-sheet.html`)**가 함께 있습니다. 빌드 도구·프레임워크 없이 HTML/CSS/바닐라 JS + 로컬 번들 `SheetJS(xlsx)`·`euckr.js`로 동작하며, GitHub Pages에 그대로 배포할 수 있습니다.

- 배포 주소(예정): <https://sheettool.modudot.com/>
- 카드 명세서 소비 해부기: <https://sheettool.modudot.com/card-analyzer.html>
- 두 표 비교(Diff)·키 병합: <https://sheettool.modudot.com/diff-merge.html>
- 여러 파일 합치기·시트 분리: <https://sheettool.modudot.com/merge-split.html>
- 개인정보 자동 마스킹: <https://sheettool.modudot.com/mask-sheet.html>
- 저장소: <https://github.com/kmu0201/sheet-tool>
- 기준일: 2027-01-03 (푸터 최종 검토일 2027-01-03 통일)

## 주요 기능

| 영역 | 내용 |
| --- | --- |
| 📥 **입력** | 드래그 앤 드롭 · 파일 선택(`.xlsx` `.xls` `.csv` `.tsv` `.json`, 최대 50MB) · CSV/TSV/JSON 텍스트 붙여넣기 · XLSX 다중 시트 선택 |
| 🔤 **인코딩** | `UTF-8` / `EUC-KR(CP949)` 자동 감지(BOM·엄격 UTF-8 검사)와 직접 선택 — 한국 엑셀 CSV 한글 깨짐 해결 |
| 🔁 **형식 변환** | `XLSX` · `CSV (UTF-8, BOM 옵션)` · `CSV (EUC-KR)` · `TSV` · `JSON (예쁘게/압축)` |
| 🧹 **데이터 정리** | 빈 행 제거 · 중복 행 제거(전체 행 / 특정 열) · 열 기준 오름차순·내림차순 정렬(숫자·날짜·문자 자연 정렬) · 열 포함/제외 체크박스 · 첫 행 헤더 사용 토글 · 검색/필터 |
| 📊 **통계·미리보기** | 원본 행 · 결과 행 · 열 수 · 빈 행 제거 · 중복 제거 · 필터 제외 수 실시간 카드, 최대 100행 미리보기 표(모바일 가로 스크롤) |
| 💾 **출력** | 변환 파일 다운로드(`원본이름-modudot.확장자`) · 클립보드 복사(XLSX는 엑셀 붙여넣기용 TSV로 복사) |
| 💳 **카드 명세서 소비 해부기** | `/card-analyzer.html` — 카드 명세서 `.csv`·`.tsv`·`.xlsx`(EUC-KR/CP949 자동 감지, 최대 10MB·20,000행)를 열 자동 매핑(날짜·가맹점·금액·할부/구분, 수동 보정 드롭다운) 뒤 **고정비 · 식비/카페/편의점 · 교통/주유 · 쇼핑/의류 · 일회성 큰 지출(기준 금액 조정, 기본 15만 원·평균 3배) · 반복 결제/구독 의심(같은 가맹점·비슷한 금액 다른 날 2회 이상, 주기 표시) · 기타**로 자동 분류. 총액·평소 소비 vs 큰 한 방, 순수 CSS 카테고리 비중 바 차트, 반복 결제 목록, 분류된 거래 내역, 정리된 CSV(UTF-8 BOM) 다운로드, 내장 샘플 명세서 원클릭 체험. 취소·환불 행은 합계에서 제외. **서버 전송 0바이트** 배지 |
| ↔️ **두 표 비교(Diff)·키 병합** | `/diff-merge.html` — 파일 A(원본)·파일 B(이후) `.csv`·`.tsv`·`.xlsx`(파일당 10MB·20,000행, EUC-KR 자동 감지)를 키 열(자동 추정·수동 선택, 헤더 이름 기준 열 자동 정렬)로 짝지어 **추가된 행 · 삭제된 행 · 변경된 행 · 변경된 셀(이전→이후 주황 강조) · 동일 행** 건수와 필터 탭(전체·변경·추가·삭제·동일), 변경된 셀 목록, 결과 CSV·XLSX 저장. 내장 예시 파일 체험. **서버 전송 0바이트** |
| 🗂️ **여러 파일 합치기·시트 분리** | `/merge-split.html` — 모드 ①: 최대 20개 파일(파일당 20MB, 결과 100,000행)을 **헤더 이름 자동 맞춤**으로 하나로 합치고 **출처 파일명 열 옵션**·첫 행 헤더 설정 → CSV(UTF-8 BOM)·XLSX 저장. 모드 ②: 다중 시트 `.xlsx`(시트 최대 50개) → 체크한 시트마다 **CSV 1개(UTF-8 BOM)**로 나눠 **ZIP**(외부 라이브러리 없이 브라우저에서 생성, UTF-8 파일 이름)으로 다운로드. 내장 예시 체험 |
| 🛡️ **개인정보 자동 마스킹** | `/mask-sheet.html` — `.csv`·`.tsv`·`.xlsx`(최대 10MB·20,000행)에서 **전화번호·이메일·주민등록번호·카드번호·계좌번호** 열을 자동 감지(열 값 30% 이상 일치)해 `010-****-5678`·`ho***@example.com`·`990101-1******`·`1234-****-****-3456`·`110-***-**6789`로 부분 마스킹. 열마다 유형·방식(부분 마스킹/전체 가리기) 수동 지정, **전/후 비교** 목록·마스킹 후 미리보기, CSV·XLSX 저장. **서버 전송 0바이트** 강조 |
| 🔒 **광고 슬롯 예약** | 정책 3종(`about`·`privacy`·`terms`)을 제외한 콘텐츠 페이지(`index`·`guide-euckr`·`card-analyzer`)에 표준 `.ad-slot` 빈 컨테이너. `:empty{display:none}`으로 승인 전 완전히 숨고, 승인 후 광고가 들어오면 `min-height:90px`(데스크톱 250px)·상단 `광고` 라벨·주변 28px 간격이 자동 적용됩니다 |
| 안전 · 신뢰 | 상단 `🔒 100% 기기 내부 처리 — 파일이 서버로 전송되지 않습니다` 배지, `textContent` 전용 표 렌더링, CSP meta, 사용 가이드·FAQ(FAQPage JSON-LD) |
| SEO | `CNAME`(sheettool.modudot.com), `robots.txt`, `sitemap.xml`(9 URL, lastmod 2027-01-03), `ads.txt`, canonical·OG, `404.html`, `card-analyzer.html`, `diff-merge.html`, `merge-split.html`, `mask-sheet.html`, `about.html`, `privacy.html`, `terms.html` |

## 구성

```
index.html            메인 도구 + 사용 가이드 + FAQ(FAQPage JSON-LD) + CSP meta
card-analyzer.html    카드 명세서 CSV 소비 해부기 — 업로드·샘플·차트·반복 결제·FAQ(WebApplication·BreadcrumbList·FAQPage JSON-LD)
diff-merge.html       두 표 비교(Diff)·키 병합 — 두 파일 업로드·키 열·필터 탭·변경 셀 강조·CSV/XLSX
merge-split.html      여러 파일 합치기(헤더 자동 맞춤·출처 파일명 열)·다중 시트 → CSV 묶음 ZIP
mask-sheet.html       개인정보 자동 마스킹 — 열 자동 감지·수동 유형/방식·전/후 비교·CSV/XLSX
about.html            사이트 소개
privacy.html          개인정보 처리방침 (파일 미전송·AdSense 쿠키 안내)
terms.html            이용약관 및 면책 고지
404.html              GitHub Pages 404
styles.css            공통 스타일 (화이트 + 네이비 + 에메랄드, 320px~4K 반응형: --max clamp(1040px,90vw,1360px)·2400px↑ 1440px 중앙 정렬,
                      설정 패널 접기·추가 정리 옵션 <details> 아코디언, <960px은 결과 → 설정 순서) + 변환기·카드 분석기 전용 표·통계·차트·광고 슬롯 스타일
core.js               순수 함수 코어 — 인코딩 감지/디코딩, RFC4180 CSV·TSV 파서/직렬화, JSON 변환,
                      빈 행·중복 제거·정렬·열 선택·검색 파이프라인, 통계, 파일명 정리
card-core.js          카드 명세서 순수 함수 코어 — 금액·날짜 해석, 열 자동 매핑, 규칙 기반 분류(고정비·식비/카페/편의점·교통/주유·
                      쇼핑/의류·일회성 큰 지출·반복 결제/구독 의심·기타), 반복 결제 묶음·주기 계산, 집계, 정리된 CSV 행, 내장 샘플
euckr.js              CP949(EUC-KR) 인코더 표 (tools/gen-euckr.py로 생성, 56KB)
app.js                변환기 화면 동작 — 드롭존·붙여넣기·시트 선택·옵션·미리보기·다운로드·클립보드
card-analyzer.js      카드 분석기 화면 동작 — 파일 읽기·인코딩 선택·열 매핑 보정·임계값·차트·반복 목록·CSV 저장
diff-core.js          두 표 비교 순수 함수 코어 — 헤더 기준 열 합치기, 키 색인, 추가·삭제·변경·동일 판정, 변경 셀, 결과 행, 내장 예시
diff-merge.js         두 표 비교 화면 동작 — 두 파일 드롭존·키 열 자동/수동 선택·필터 탭·주황 강조 표·CSV/XLSX 저장
merge-core.js         합치기·시트 분리 순수 함수 코어 — 헤더 합집합 병합, 출처 파일명 열, 시트 CSV 이름 정리, ZIP(store·CRC32·UTF-8 이름) 생성
merge-split.js        합치기·시트 분리 화면 동작 — 모드 탭, 다중 파일 목록, 미리보기·저장, 시트 체크·ZIP 다운로드
mask-core.js          개인정보 마스킹 순수 함수 코어 — 5가지 패턴 감지, 열별 판별, 부분 마스킹·전체 가리기, 변경 목록·유형 통계, 내장 예시
mask-sheet.js         개인정보 마스킹 화면 동작 — 파일 읽기, 열 설정(유형·방식), 전/후 비교·미리보기, CSV/XLSX 저장
vendor/xlsx.full.min.js  SheetJS 0.20.3 공식 배포 번들(로컬 포함, 수정 없음, Apache-2.0)
vendor/xlsx.LICENSE.txt · vendor/README.md  라이선스·출처·SHA-256 기록
tools/gen-euckr.py    euckr.js 생성기 (Python 표준 코덱 cp949 매핑 → 압축 이진 표)
favicon.svg
sw.js / pwa.js    오프라인 캐시 서비스 워커·등록 스크립트 (앱 설치는 모두닷 통합 앱)
icon-192.png · icon-512.png · icon-maskable-*.png · apple-touch-icon.png    홈 화면 앱 아이콘
CNAME robots.txt sitemap.xml ads.txt _config.yml   (Jekyll exclude: tests·tools·README.md·*.py·vendor/README.md 배포 제외)
tests/
  make-test-fixtures.py  샘플 CSV(UTF-8·EUC-KR)·TSV·JSON·XLSX(2시트)·악성 셀·250행 + 카드 명세서(EUC-KR·헤더 없는 CSV·TSV·XLSX) 픽스처 생성
  check-site.py          메타·SEO·FAQ JSON-LD 일치·CSP·드롭다운 3그룹 9개·광고 슬롯(정책 3종 제외)·최종 검토일·XSS 위생·로컬 번들 해시 정적 검사
  browser-check.py       Playwright Chromium 실제 업로드·변환·다운로드 재파싱·XSS·모바일 + 카드 명세서 분류·차트·반복 결제·CSV 검사 + 스크린샷
  new-tools-check.py     신규 3종(두 표 비교·합치기/시트 분리·마스킹) Playwright 검증 — 업로드·키 대응·필터 탭·CSV/XLSX 재파싱·ZIP 해제·마스킹 전/후·모바일 넘침·외부 요청 0건
```

## 로컬 번들 방식

- **SheetJS(xlsx) 0.20.3**: 공식 CDN `https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js`(951,904바이트, SHA-256 `cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41`)를 그대로 `vendor/xlsx.full.min.js`로 포함했습니다. 외부 CDN 요청이 없으며 CSP `script-src 'self'`가 로컬 스크립트만 허용합니다.
- **CP949 인코더**: 브라우저에는 EUC-KR 인코더가 없어, Python 표준 코덱 `cp949`의 유니코드→2바이트 매핑 17,048자(한글 음절 11,172 + 나머지 5,876)를 varint 압축 표로 만들어 `euckr.js`에 넣었습니다. `CSV (EUC-KR)` 출력과 CP949에 없는 글자(이모지 등) `?` 치환 개수 안내에 씁니다.

## 카드 명세서 소비 해부기 (`/card-analyzer.html`)

- **입력**: `.csv`·`.tsv`·`.xlsx`(최대 10MB·20,000행) 파일 업로드 또는 내장 샘플 명세서(2개월 48행, 취소 1건 포함) 원클릭 체험. TXT 인코딩 자동 감지(`SheetCore.decodeBytes`: UTF-8 / EUC-KR·CP949) + 직접 선택 보정, 엑셀은 ZIP/OLE 서명을 확인한 뒤 첫 시트를 읽습니다.
- **열 자동 매핑**: 헤더 이름 점수(이용일자·거래일시·이용처·가맹점·승인금액·이용금액·할부/구분 등) + 실제 값 성격(날짜·숫자·텍스트·일시불/할부/취소) 점수로 날짜·가맹점·금액·할부/구분 열을 고르고, 설정 패널 드롭다운으로 언제든 바꿀 수 있습니다. 첫 행이 날짜+숫자 데이터면 헤더 없는 파일로 자동 인식합니다.
- **분류 우선순위**: ① 고정비(통신·인터넷·구독·보험·관리비·공과금·세금 키워드) → ② 반복 결제/구독 의심(고정비 외 가맹점에서 비슷한 금액 ±3%·±500원 이내가 다른 날 2회 이상, 매일/주간/격주/월간/비정기 주기 표시) → ③ 일회성 큰 지출(기준 금액 기본 150,000원 이상 또는 평균 결제 금액의 3배 이상, 기준 금액 조정 가능) → ④ 식비/카페/편의점 → ⑤ 교통/주유 → ⑥ 쇼핑/의류 → ⑦ 기타. ‘할부/구분’에 취소·환불이 있으면 합계에서 제외하고 건수를 안내합니다.
- **출력**: 총액·평소 소비 vs 큰 한 방·고정비·반복 결제·평균 결제 금액 카드, 순수 CSS 막대 차트(`.ca-bars`·`.ca-bar-*`, 외부 차트 라이브러리 없음), 반복 결제 목록, 분류된 거래 내역 표(최대 100행), 정리된 CSV(`이용일자, 가맹점, 이용금액, 자동분류, 반복결제, 할부/구분` · UTF-8 BOM · `원본이름-card-analysis.csv`).
- **로컬 보안**: `card-core.js`·`card-analyzer.js`는 DOM 주입 API·네트워크 요청·저장소 API를 쓰지 않으며, 파일 업로드·분석 중 서버·외부로 나가는 요청은 0건입니다(브라우저 검사로 확인).

## 두 표 비교·합치기/시트 분리·개인정보 마스킹 (`/diff-merge.html` · `/merge-split.html` · `/mask-sheet.html`)

- **두 표 비교(Diff)·키 병합(`diff-merge.html`)**: 파일 A(원본)와 B(이후)를 키 열로 짝지어 같은 열 이름 기준으로 비교합니다. 키 열은 헤더 이름(코드·사번·이메일 등)과 값 모양으로 자동 추정하고, B는 이름이 같은 열을 자동 대응(다르면 수동 선택)합니다. 행은 추가(B에만)·삭제(A에만)·변경(값이 다름)·동일로 나뉘고, 바뀐 칸은 `이전 → 이후` 주황 강조(`.diff-old`·`.diff-new`·`td.diff-cell.is-changed`)로 표시하며 별도 ‘변경된 셀’ 목록도 제공합니다. 결과 CSV·XLSX 열은 `상태, 키, 비교 열(이후 값), 변경 내역`이며 XLSX는 앞자리 0 보존을 위해 텍스트로 저장합니다.
- **여러 파일 합치기·시트 분리(`merge-split.html`)**: 모드 ①은 최대 20개 파일을 헤더 이름 합집합(처음 나온 순서)으로 맞춰 병합하고 `출처 파일명 열 추가`·첫 행 헤더 사용 옵션, CSV(UTF-8 BOM)/XLSX 저장을 제공합니다. 모드 ②는 다중 시트 XLSX의 시트를 체크해 시트별 CSV(UTF-8 BOM)를 `원본이름-시트이름.csv` 규칙으로 묶은 ZIP을 만듭니다. ZIP은 외부 라이브러리 없이 `MergeCore.makeZip()`(store 방식·CRC32·UTF-8 파일 이름 플래그 `0x0800`)으로 브라우저에서 직접 생성합니다.
- **개인정보 자동 마스킹(`mask-sheet.html`)**: 전화번호·이메일·주민등록번호·카드번호·계좌번호를 셀 단위로 판정(우선순위 주민→카드→전화→이메일→계좌)하고, 열 안 비어 있지 않은 값의 30% 이상이 맞으면 그 열을 자동 제안합니다. 열마다 유형(자동 감지·마스킹 안 함·5가지 유형)과 방식(부분 마스킹·전체 가리기)을 바꿀 수 있고, `마스킹 전 → 후 비교` 목록과 마스킹 후 미리보기(상위 100행, 주황 셀)를 보여 줍니다. 전체 가리기는 하이픈·공백 모양만 남기고 `*`로 바꿉니다(`010-1234-5678` → `***-****-****`). CSV·XLSX 저장 이름은 `원본이름-masked`.
- **로컬 보안**: 신규 코어·화면 스크립트 6개는 `innerHTML`·`eval`·`fetch`·`XMLHttpRequest`·`localStorage`·`FormData`를 쓰지 않으며, 업로드·처리·다운로드 중 외부·서버 요청은 0건입니다(브라우저 검사로 확인). 내장 예시 데이터는 전부 허구 값(`010-1234-5678`·`hong.gildong@example.com`·`990101-1234567` 등)만 사용합니다.

## 광고 슬롯 예약

- 정책 3종(`about.html`·`privacy.html`·`terms.html`)을 제외한 콘텐츠 페이지에 빈 `<div class="ad-slot" data-ad-slot="..." aria-hidden="true"></div>`를 두었습니다: `index.html`(`index-top`·`index-bottom`), `guide-euckr.html`(`guide-euckr-top`·`guide-euckr-mid`), `card-analyzer.html`(`card-analyzer-top`·`card-analyzer-after-result`·`card-analyzer-bottom`), `diff-merge.html`·`merge-split.html`·`mask-sheet.html`(각 `-top`·`-after-result`·`-bottom`).
- 승인 전에는 `:empty`라 `display:none`(빈 칸·여백 0). 애드센스 승인 후 해당 컨테이너 안에 광고 코드/요소를 넣으면 CSS만으로 상단 `광고` 라벨(`::before`), `min-height:90px`(768px 이상 250px), 주변 28px 간격이 적용됩니다. 다운로드 버튼과는 24px 이상 떨어집니다.

## 보안 위생

- 미리보기 표는 `createElement` + `textContent`로만 그립니다(`innerHTML`/`outerHTML`/`insertAdjacentHTML`/`document.write` 미사용).
- `<script>alert(1)</script>`, `<img src=x onerror=alert(1)>` 같은 셀 값도 글자 그대로 표시되며 실행되지 않습니다(브라우저 검사로 확인).
- `app.js`는 `localStorage`/`sessionStorage`/`fetch`/`XMLHttpRequest`/`sendBeacon`/`FormData`를 사용하지 않습니다. 파일은 기기 밖으로 나가지 않습니다.
- `<meta http-equiv="Content-Security-Policy">`: `default-src 'self'`, `object-src 'none'`, `base-uri 'self'`, `form-action 'self'`. 스크립트는 `'self'`(로컬 xlsx·euckr·core·app)와 인라인 메뉴 스크립트, Google AdSense 도메인만 허용합니다.
- `target="_blank"` 외부 링크에는 모두 `rel="noopener noreferrer"`를 붙였습니다.
- 다운로드 파일명은 경로 구분자·제어문자·양방향 제어문자·`<>:"\` 계열 금지 문자를 제거하고 120자로 제한합니다.
- 공개 문의 메일은 `contact@modudot.com`만 사용합니다.

## 검증 실행

```bash
# 픽스처 생성 (openpyxl 필요)
python3 tests/make-test-fixtures.py

# 정적 검사
python3 tests/check-site.py

# 신규 3종 전용 브라우저 검사 (로컬 서버 자동 기동)
PLAYWRIGHT_BROWSERS_PATH=/workspace/.cache/ms-playwright \
LD_LIBRARY_PATH=/workspace/.browser-libs/usr/lib/x86_64-linux-gnu \
python3 tests/new-tools-check.py

# 로컬 서버 + Playwright 브라우저 검사
python3 -m http.server 8778 --bind 127.0.0.1 --directory . &
PLAYWRIGHT_BROWSERS_PATH=/workspace/.cache/ms-playwright \
LD_LIBRARY_PATH=/workspace/.browser-libs/usr/lib/x86_64-linux-gnu \
python3 tests/browser-check.py
```

브라우저 검사는 UTF-8/EUC-KR CSV·JSON·XLSX(2시트)·악성 셀·250행 파일과 카드 명세서(EUC-KR CSV·헤더 없는 CSV·TSV·XLSX)를 실제로 업로드해 변환·분류·다운로드한 뒤 Python(csv·json·openpyxl·cp949)으로 다시 읽어 데이터 무결성을 확인하고, XSS 0건, 320·390·414·1280px 가로 넘침 0, 카드 분석기 업로드 중 서버·외부 요청 0건을 검사한 뒤 스크린샷 `sheettool-desktop.png`, `sheettool-mobile.png`, `sheettool-result.png`, `sheettool-card-analyzer.png`, `sheettool-card-analyzer-mobile.png`를 `/workspace/modudot-verify`에 저장합니다. `new-tools-check.py`는 신규 3종의 예시·실제 파일(EUC-KR CSV·열 순서가 다른 파일·TSV·다중 시트 XLSX)을 업로드해 비교 통계·필터 탭·변경 셀 강조·키 자동 대응·헤더 자동 맞춤·출처 파일명 열·ZIP 해제 내용·마스킹 전/후·다운로드 CSV/XLSX를 다시 읽어 확인하고, 320·390·1280px 가로 넘침 0과 `sheettool-diff-merge*.png`·`sheettool-merge-split*.png`·`sheettool-mask-sheet*.png` 스크린샷을 남깁니다.

## 배포

`main` 브랜치에 푸시한 뒤 GitHub 저장소 Settings → Pages에서 Source를 `Deploy from a branch` → `main` / `/ (root)`로 한 번 켜면 GitHub Pages가 `https://sheettool.modudot.com/`로 배포합니다. `_config.yml`(Jekyll `exclude`)이 `tests/`·`tools/`·`README.md`·`*.py`·`vendor/README.md`를 배포 산출물에서 제외하므로 개발 파일은 라이브로 서빙되지 않습니다(`.nojekyll`을 두면 전체가 그대로 공개되므로 두지 않습니다). Cloudflare DNS에 `sheettool.modudot.com` → `kmu0201.github.io` CNAME 레코드가 필요합니다. `CNAME`·`sitemap.xml`·`robots.txt`·`canonical`·`og:url`의 주소를 바꿀 때는 함께 수정하세요.
