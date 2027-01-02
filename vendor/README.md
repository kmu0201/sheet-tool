# vendor — 로컬 번들 라이브러리

외부 CDN 대신 저장소에 직접 포함한 서드파티 파일입니다. 페이지는 이 파일만 `./vendor/`에서 불러오며, 어떤 파일 내용도 서버나 외부로 전송하지 않습니다.

## xlsx.full.min.js

| 항목 | 내용 |
| --- | --- |
| 라이브러리 | [SheetJS Community Edition (xlsx)](https://sheetjs.com/) 0.20.3 — XLSX/XLS 읽기·XLSX 쓰기 |
| 원본 출처 | 공식 SheetJS CDN `https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js` (공식 배포 tarball `https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz`의 `package/dist/xlsx.full.min.js`와 바이트 동일) |
| SHA-256 | `cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41` |
| 크기 | 951,904 바이트 |
| 라이선스 | Apache-2.0 (`xlsx.LICENSE.txt`) |

`xlsx.full.min.js`는 원본 배포 파일을 한 바이트도 고치지 않고 그대로 넣었습니다. 선택한 버전은 `https://cdn.sheetjs.com/xlsx.lst`에서 확인한 최신 안정 버전(0.20.3)입니다.

정적 검사로 확인한 내용:

- 번들 안에 `eval(`, `new Function`, `Function(`, `fetch(`, `XMLHttpRequest`, `document.write`, `localStorage`, `WebSocket`, `sendBeacon` 호출이 없습니다.
- `innerHTML` 문자열은 번들 전체에서 **DOM 표를 읽는 `table_to_book` 계열 코드 한 곳**에만 나옵니다. 이 사이트는 `table_to_book`·`sheet_to_html` 등 DOM/HTML 표 변환 함수를 호출하지 않으며, 파일은 `XLSX.read(bytes, { type: 'array' })`로만 읽고 HTML 문자열을 라이브러리에 넘기지 않습니다. 미리보기 표도 직접 `createElement` + `textContent`로 그립니다.
- CSP `script-src 'self'`가 이 로컬 파일만 허용합니다.

## 그 밖의 로컬 구현

- `euckr.js` — `tools/gen-euckr.py`로 생성한 **CP949(EUC-KR) 인코더 표**(한글 음절 11,172자 + 나머지 5,876자, 표 SHA-256 `4689527f32da1818c32c2360097edfa237bb8fb759e9985336e31b8d986cf15d`). 브라우저의 `TextDecoder('euc-kr')`는 CP949 읽기만 지원하고 `TextEncoder`는 UTF-8만 지원하므로, `CSV (EUC-KR)` 저장을 위해 Python 표준 코덱 `cp949`의 매핑을 뽑아 넣었습니다.
- CSV/TSV 파서·직렬화, JSON 변환, 정리 파이프라인은 모두 `core.js`의 순수 JavaScript 구현입니다.
