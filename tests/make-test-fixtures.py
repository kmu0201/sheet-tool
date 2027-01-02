#!/usr/bin/env python3
"""테스트 픽스처 생성 — UTF-8/EUC-KR CSV, TSV, JSON, XLSX(2시트), 악성 셀 CSV, 250행 CSV.

실행: python3 tests/make-test-fixtures.py
"""
import json
import pathlib

from openpyxl import Workbook

ROOT = pathlib.Path(__file__).resolve().parents[1]
FIX = ROOT / "tests" / "fixtures"
FIX.mkdir(parents=True, exist_ok=True)

# 1) UTF-8 CSV — 한글 헤더, 빈 행(쉼표만), 완전 빈 줄, 중복 2건, 따옴표 안 쉼표
SAMPLE_UTF8 = """이름,부서,입사일,급여,도시
김민수,보안팀,2021-03-02,52000000,대전
이지은,개발팀,2019-11-15,61000000,서울
,,,,
김민수,보안팀,2021-03-02,52000000,대전

박서연,마케팅,2020-07-01,48000000,부산
최준호,보안팀,2022-01-10,55000000,대전
이지은,개발팀,2019-11-15,61000000,서울
홍길동,"보안팀, 모의해킹",2023-05-20,47000000,세종
"""
(FIX / "sample-utf8.csv").write_bytes(SAMPLE_UTF8.encode("utf-8"))

# 2) EUC-KR(CP949) CSV — 한국 엑셀이 저장하는 형식
SAMPLE_EUCKR = """제품명,수량,가격
노트북,2,1500000
마우스,10,25000
노트북,2,1500000

키보드,3,89000
"""
(FIX / "sample-euckr.csv").write_bytes(SAMPLE_EUCKR.encode("cp949"))

# 3) UTF-8 BOM CSV (작은 샘플)
SAMPLE_BOM = "이름,점수\n김하늘,90\n이바다,85\n"
(FIX / "sample-utf8-bom.csv").write_bytes(b"\xef\xbb\xbf" + SAMPLE_BOM.encode("utf-8"))

# 4) JSON — 객체 배열(한글 키, 숫자, 중복 1건)
sample_json = [
    {"도시": "대전", "인구": 1500000, "권역": "충청"},
    {"도시": "서울", "인구": 9400000, "권역": "수도권"},
    {"도시": "부산", "인구": 3300000, "권역": "영남"},
    {"도시": "대전", "인구": 1500000, "권역": "충청"},
]
(FIX / "sample.json").write_text(json.dumps(sample_json, ensure_ascii=False, indent=2), encoding="utf-8")

# 5) TSV — 자연 정렬 확인용(항목2 < 항목10)
SAMPLE_TSV = "항목\t값\n항목10\t3\n항목2\t20\n항목1\t100\n"
(FIX / "sample.tsv").write_text(SAMPLE_TSV, encoding="utf-8")

# 6) XLSX — 시트 2개(직원: 빈 행 + 중복, 매출: 숫자)
wb = Workbook()
ws = wb.active
ws.title = "직원"
for row in [
    ["이름", "직급", "연봉"],
    ["박지훈", "책임", 62000000],
    ["이수진", "선임", 51000000],
    [None, None, None],
    ["박지훈", "책임", 62000000],
    ["정하늘", "사원", 39000000],
    ["김도윤", "선임", 53000000],
]:
    ws.append(row)
ws2 = wb.create_sheet("매출")
for row in [
    ["월", "매출액"],
    ["2026-01", 120000000],
    ["2026-02", 135000000],
    ["2026-03", 118000000],
]:
    ws2.append(row)
wb.save(FIX / "sample-xlsx.xlsx")

# 7) 악성 셀 값 CSV — XSS·수식 문자열 확인 (RFC4180 따옴표 처리)
import csv as _csv

with (FIX / "malicious.csv").open("w", encoding="utf-8", newline="") as fp:
    w = _csv.writer(fp)
    w.writerow(["이름", "메모", "링크"])
    w.writerow(["공격자", "<script>alert(1)</script>", "javascript:alert(2)"])
    w.writerow(["테스트", "<img src=x onerror=alert(3)>", '"><svg onload=alert(4)>'])
    w.writerow(["정상", "안전한 메모", "https://example.com/?a=1&b=2"])
    w.writerow(["수식", "=SUM(A1:A2)", "+1+2"])

# 8) 250행 CSV — 미리보기 100행 제한·전체 다운로드 확인
big = ["번호,이름,점수"]
for i in range(1, 251):
    big.append(f"{i},참가자{i},{i * 3 % 100}")
(FIX / "big-250.csv").write_text("\n".join(big) + "\n", encoding="utf-8")

# 9) CSV가 아닌 파일
(FIX / "not-a-sheet.txt").write_text("plain text", encoding="utf-8")

# 10) 카드 명세서 — EUC-KR(CP949), 카드사식 다른 열 이름(거래일시·이용처·승인금액·할부개월·결제구분)
CARD_EUCKR = """거래일시,이용처,승인금액,할부개월,결제구분
2026-12-01 09:12,KT 통신요금,55000,0,일시불
2026-12-02 08:30,스타벅스 대전둔산점,5900,0,일시불
2026-12-03 12:10,배달의민족,24500,0,일시불
2026-12-04 18:40,GS칼텍스 유성주유소,65000,0,일시불
2026-12-05 11:00,무신사,78000,0,일시불
2026-12-06 15:20,애플 스토어,9900,0,일시불
2026-12-07 10:00,아파트관리비,198000,0,일시불
2026-12-08 20:00,교보문고,32000,0,일시불
2026-12-09 14:00,쿠팡,45000,0,취소
2026-12-10 16:00,하이마트,850000,3,할부
2026-12-11 09:00,넷플릭스,17000,0,일시불
2026-12-12 08:00,CU,4500,0,일시불
2026-12-13 19:30,코레일,26500,0,일시불
2026-12-14 13:00,올리브영,18900,0,일시불
2026-12-15 10:00,애플 스토어,9900,0,일시불
2026-12-16 21:00,배달의민족,19000,0,일시불
2026-12-17 07:40,GS칼텍스 유성주유소,62000,0,일시불
2026-12-18 12:00,맥도날드,8900,0,일시불
2026-12-19 09:00,삼성화재,72000,0,일시불
2026-12-20 10:00,이마트,38500,0,일시불
2026-12-21 17:00,카카오T 택시,12800,0,일시불
"""
(FIX / "card-statement-euckr.csv").write_bytes(CARD_EUCKR.encode("cp949"))

# 11) 카드 명세서 — UTF-8, 금액에 원·쉼표·괄호, 헤더가 없는 파일
CARD_HEADERLESS = """2026-12-01,SKT 통신요금,"69,000원",일시불
2026-12-02,김밥천국,"9,500원",일시불
2026-12-03,다이소,"12,000원",일시불
"""
(FIX / "card-statement-nohdr.csv").write_bytes(CARD_HEADERLESS.encode("utf-8"))

# 12) 카드 명세서 — TSV
CARD_TSV = "이용일자\t가맹점\t금액\t구분\n2026-12-01\t지하철\t1400\t일시불\n2026-12-02\t스타벅스\t4100\t일시불\n2026-12-03\tSKT 통신요금\t55000\t일시불\n"
(FIX / "card-statement.tsv").write_text(CARD_TSV, encoding="utf-8")

# 13) 카드 명세서 — XLSX (날짜 셀이 실제 날짜 타입)
from datetime import datetime as _dt

wbc = Workbook()
wsc = wbc.active
wsc.title = "명세서"
for row in [
    ["이용일자", "가맹점명", "이용금액", "할부/구분"],
    [_dt(2026, 12, 1), "SKT 통신요금", 69000, "일시불"],
    [_dt(2026, 12, 2), "배달의민족", 24000, "일시불"],
    [_dt(2026, 12, 3), "무신사", 55000, "일시불"],
]:
    wsc.append(row)
wbc.save(FIX / "card-statement.xlsx")

if __name__ == "__main__":
    for f in sorted(FIX.iterdir()):
        print(f"{f.name:24} {f.stat().st_size:>8} bytes")
