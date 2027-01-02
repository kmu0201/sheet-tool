#!/usr/bin/env python3
"""euckr.js 생성기 — CP949(EUC-KR 확장 완성형) 인코더 테이블을 브라우저용 JS로 만든다.

브라우저의 TextEncoder는 UTF-8만 지원하고 TextDecoder('euc-kr')는 CP949로 **읽기**만 된다.
엑셀에서 한글이 깨지지 않는 `CSV (EUC-KR)` 출력을 위해, Python 표준 코덱 `cp949`에서
유니코드 → 2바이트 매핑을 뽑아 압축한 표를 만들어 euckr.js에 넣는다.

표 형식 (base64로 인코딩한 이진 데이터):
  1) 한글 음절 11,172개(AC00..D7A3)의 코드 2바이트씩, 코드포인트 순서
  2) 나머지 문자: (이전 코드포인트와의 차이 varint, 코드 2바이트) 반복, 코드포인트 오름차순

실행: python3 tools/gen-euckr.py  → 저장소 루트에 euckr.js 생성
"""
import base64
import hashlib
import pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]
OUT = ROOT / "euckr.js"
HANGUL_START = 0xAC00
HANGUL_END = 0xD7A3


def varint(n: int) -> bytes:
    out = bytearray()
    while True:
        b = n & 0x7F
        n >>= 7
        if n:
            out.append(b | 0x80)
        else:
            out.append(b)
            return bytes(out)


def main():
    codes: dict[int, bytes] = {}
    for cp in range(0x80, 0x110000):
        if cp > 0xFFFF:
            break
        try:
            b = chr(cp).encode("cp949")
        except UnicodeEncodeError:
            continue
        if len(b) == 2:
            codes[cp] = b

    hangul = [codes[cp] for cp in range(HANGUL_START, HANGUL_END + 1)]
    assert len(hangul) == 11172 and all(hangul), "모든 한글 음절이 CP949로 인코딩되어야 함"

    blob = bytearray()
    for code in hangul:
        blob += code
    prev = 0
    rest = sorted(cp for cp in codes if not (HANGUL_START <= cp <= HANGUL_END))
    for cp in rest:
        blob += varint(cp - prev)
        blob += codes[cp]
        prev = cp

    b64 = base64.b64encode(bytes(blob)).decode("ascii")
    digest = hashlib.sha256(bytes(blob)).hexdigest()
    js = (
        "/* 자동 생성: tools/gen-euckr.py — CP949(EUC-KR) 인코더 테이블 (읽지 말고 그대로 사용) */\n"
        "/* 데이터: 한글 음절 11,172개(AC00..D7A3) 코드 + 나머지 %d자 (varint delta + 코드), SHA-256 %s */\n"
        "window.SheetEuckr = (function () {\n"
        "  'use strict';\n"
        "  var B64 = '%s';\n"
        "  var HANGUL_START = 0xAC00, HANGUL_COUNT = 11172;\n"
        "  var raw = null, hangul = null, restCps = null, restCodes = null;\n"
        "  function init() {\n"
        "    if (raw) return;\n"
        "    var bin = atob(B64);\n"
        "    var n = bin.length;\n"
        "    raw = new Uint8Array(n);\n"
        "    for (var i = 0; i < n; i++) raw[i] = bin.charCodeAt(i);\n"
        "    hangul = new Uint16Array(HANGUL_COUNT);\n"
        "    var p = 0;\n"
        "    for (var h = 0; h < HANGUL_COUNT; h++) {\n"
        "      hangul[h] = (raw[p] << 8) | raw[p + 1];\n"
        "      p += 2;\n"
        "    }\n"
        "    restCps = []; restCodes = [];\n"
        "    var cp = 0;\n"
        "    while (p < n) {\n"
        "      var shift = 0, delta = 0, b;\n"
        "      do { b = raw[p++]; delta |= (b & 0x7F) << shift; shift += 7; } while (b & 0x80);\n"
        "      cp += delta;\n"
        "      restCps.push(cp);\n"
        "      restCodes.push((raw[p] << 8) | raw[p + 1]);\n"
        "      p += 2;\n"
        "    }\n"
        "  }\n"
        "  function lookupOther(cp) {\n"
        "    var lo = 0, hi = restCps.length - 1;\n"
        "    while (lo <= hi) {\n"
        "      var mid = (lo + hi) >> 1, v = restCps[mid];\n"
        "      if (v === cp) return restCodes[mid];\n"
        "      if (v < cp) lo = mid + 1; else hi = mid - 1;\n"
        "    }\n"
        "    return -1;\n"
        "  }\n"
        "  function isEncodableCode(cp) {\n"
        "    if (cp < 0x80) return true;\n"
        "    init();\n"
        "    if (cp >= HANGUL_START && cp <= HANGUL_START + HANGUL_COUNT - 1) return true;\n"
        "    if (cp > 0xFFFF) return false;\n"
        "    return lookupOther(cp) !== -1;\n"
        "  }\n"
        "  /** UTF-16 문자열을 CP949 바이트로 인코딩한다. 표현할 수 없는 글자는 '?'(0x3F)로 바꾸고 개수를 센다. */\n"
        "  function encode(str) {\n"
        "    init();\n"
        "    var out = new Uint8Array(str.length * 2);\n"
        "    var o = 0, unencodable = 0;\n"
        "    for (var i = 0; i < str.length; i++) {\n"
        "      var cp = str.charCodeAt(i);\n"
        "      if (cp >= 0xD800 && cp <= 0xDBFF) {\n"
        "        // 서로게이트 쌍(이모지 등 U+FFFF 초과)은 CP949에 없다\n"
        "        if (i + 1 < str.length) {\n"
        "          var lo = str.charCodeAt(i + 1);\n"
        "          if (lo >= 0xDC00 && lo <= 0xDFFF) i++;\n"
        "        }\n"
        "        out[o++] = 0x3F; unencodable++;\n"
        "        continue;\n"
        "      }\n"
        "      if (cp < 0x80) { out[o++] = cp; continue; }\n"
        "      if (cp >= 0xDC00 && cp <= 0xDFFF) { out[o++] = 0x3F; unencodable++; continue; }\n"
        "      if (cp >= HANGUL_START && cp <= HANGUL_START + HANGUL_COUNT - 1) {\n"
        "        var hc = hangul[cp - HANGUL_START];\n"
        "        out[o++] = hc >> 8; out[o++] = hc & 0xFF;\n"
        "        continue;\n"
        "      }\n"
        "      var code = lookupOther(cp);\n"
        "      if (code === -1) { out[o++] = 0x3F; unencodable++; continue; }\n"
        "      out[o++] = code >> 8; out[o++] = code & 0xFF;\n"
        "    }\n"
        "    return { bytes: out.subarray(0, o), unencodable: unencodable };\n"
        "  }\n"
        "  return { encode: encode, isEncodableCode: isEncodableCode, HANGUL_COUNT: HANGUL_COUNT };\n"
        "})();\n"
    ) % (len(rest), digest, b64)
    OUT.write_text(js, encoding="utf-8")
    print(f"euckr.js 생성: {OUT.stat().st_size} bytes (b64 {len(b64)} chars), 표 SHA-256 {digest}")


if __name__ == "__main__":
    main()
