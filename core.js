/* modudot 엑셀·CSV 변환기 — 순수 함수 코어
 * 브라우저 전역(window.SheetCore)으로 동작한다. 네트워크·저장소·DOM 주입 코드 없음.
 * 담당: 인코딩 감지/디코딩, CSV/TSV 파서·직렬화, JSON 변환, 행 정리(빈 행·중복·정렬·열 선택·검색),
 *       통계 계산, 파일명 정리.
 */
(function (root) {
  'use strict';

  var MAX_PREVIEW_ROWS = 100;
  var MAX_FILE_BYTES = 50 * 1024 * 1024; /* 50MB */
  var COLLATOR = (typeof Intl !== 'undefined' && Intl.Collator)
    ? new Intl.Collator('ko', { numeric: true, sensitivity: 'base' })
    : null;

  /* ---------------- 공통 유틸 ---------------- */

  function stripBom(text) {
    if (typeof text !== 'string') return '';
    if (text.charCodeAt(0) === 0xFEFF) return text.slice(1);
    return text;
  }

  /** 0 → A, 25 → Z, 26 → AA ... 엑셀 열 머리글 */
  function columnLetter(index) {
    var n = Math.max(0, Math.floor(Number(index) || 0));
    var out = '';
    do {
      out = String.fromCharCode(65 + (n % 26)) + out;
      n = Math.floor(n / 26) - 1;
    } while (n >= 0);
    return out;
  }

  /** 다운로드 파일명 정리: 경로 구분자·제어문자·양방향 제어문자·금지 문자 제거, 120자 제한 */
  function sanitizeFileName(name, fallback) {
    var s = String(name == null ? '' : name);
    s = s.replace(/[\u0000-\u001f\u007f\u200e\u200f\u202a-\u202e\u2066-\u2069]/g, '');
    s = s.replace(/[\\/:*?"<>|]/g, '_');
    s = s.replace(/\s+/g, ' ').trim();
    s = s.replace(/^\.+/, '');
    if (s.length > 120) s = s.slice(0, 120);
    if (!s) s = fallback || 'sheet';
    return s;
  }

  /** 확장자(소문자, 점 없이) */
  function getExtension(fileName) {
    var m = /\.([A-Za-z0-9]+)$/.exec(String(fileName || ''));
    return m ? m[1].toLowerCase() : '';
  }

  function baseName(fileName) {
    var s = String(fileName || '').replace(/^.*[\\/]/, '');
    var i = s.lastIndexOf('.');
    return i > 0 ? s.slice(0, i) : s;
  }

  function formatBytes(bytes) {
    var n = Number(bytes) || 0;
    if (n < 1024) return n + ' B';
    if (n < 1024 * 1024) return (n / 1024).toFixed(1).replace(/\.0$/, '') + ' KB';
    return (n / 1024 / 1024).toFixed(1).replace(/\.0$/, '') + ' MB';
  }

  /* ---------------- 인코딩 ---------------- */

  /**
   * 바이트 배열의 인코딩을 자동 감지한다.
   * BOM → 해당 인코딩, 아니면 엄격한 UTF-8 디코딩 성공 여부로 UTF-8 / EUC-KR(CP949) 판별.
   * @returns {{encoding: 'utf-8'|'utf-16le'|'utf-16be'|'euc-kr', bom: boolean}}
   */
  function detectEncoding(bytes) {
    var u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    if (u8.length >= 3 && u8[0] === 0xEF && u8[1] === 0xBB && u8[2] === 0xBF) {
      return { encoding: 'utf-8', bom: true };
    }
    if (u8.length >= 2 && u8[0] === 0xFF && u8[1] === 0xFE) {
      return { encoding: 'utf-16le', bom: true };
    }
    if (u8.length >= 2 && u8[0] === 0xFE && u8[1] === 0xFF) {
      return { encoding: 'utf-16be', bom: true };
    }
    try {
      new TextDecoder('utf-8', { fatal: true }).decode(u8);
      return { encoding: 'utf-8', bom: false };
    } catch (e) {
      return { encoding: 'euc-kr', bom: false };
    }
  }

  /**
   * 바이트를 문자열로 디코딩한다.
   * @param {Uint8Array|ArrayBuffer} bytes
   * @param {'auto'|'utf-8'|'euc-kr'} [requested] 기본 'auto'
   * @returns {{text: string, encoding: string, bom: boolean}}
   */
  function decodeBytes(bytes, requested) {
    var u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    var want = String(requested || 'auto').toLowerCase();
    if (want === 'auto') {
      var det = detectEncoding(u8);
      var opts = det.bom ? {} : {};
      var text = new TextDecoder(det.encoding, opts).decode(u8);
      return { text: stripBom(text), encoding: det.encoding, bom: det.bom };
    }
    if (want === 'euc-kr' || want === 'cp949') {
      return { text: stripBom(new TextDecoder('euc-kr').decode(u8)), encoding: 'euc-kr', bom: false };
    }
    /* utf-8 요청 */
    var hasUtf8Bom = u8.length >= 3 && u8[0] === 0xEF && u8[1] === 0xBB && u8[2] === 0xBF;
    return { text: stripBom(new TextDecoder('utf-8').decode(u8)), encoding: 'utf-8', bom: hasUtf8Bom };
  }

  /**
   * UTF-8 엄격 디코드가 통과했더라도 EUC-KR(CP949) 바이트가 우연히 유효한 UTF-8 로 읽힌 경우
   * (예: CP949 '카트' → 'īƮ', '표' → 'ǥ')처럼 라틴 확장·그리스·키릴 등 비정상 글자가 섞였는지 살핀다.
   * 진짜 UTF-8 문서에는 보통 없는 글자들이라 경고/힌트용으로만 쓴다(디코드 방식은 바꾸지 않음).
   */
  function looksLikeMojibake(text) {
    var s = String(text == null ? '' : text);
    var strong = 0, weak = 0, hangul = 0, asciiLetters = 0;
    for (var i = 0; i < s.length; i++) {
      var c = s.charCodeAt(i);
      if (c >= 0xAC00 && c <= 0xD7A3) hangul++;
      else if ((c >= 0x1100 && c <= 0x11FF) || (c >= 0x3130 && c <= 0x318F)) hangul++;
      else if ((c >= 0x41 && c <= 0x5A) || (c >= 0x61 && c <= 0x7A)) asciiLetters++;
      else if (c >= 0x0100 && c <= 0x024F) strong++;              /* Latin Extended-A/B (ī·Ʈ·ǥ 등) */
      else if (c >= 0x1E00 && c <= 0x1EFF) strong++;              /* Latin Extended Additional */
      else if (c >= 0x0250 && c <= 0x036F) strong++;              /* IPA·수정 문자·결합 문자 */
      else if (c >= 0x0370 && c <= 0x04FF) strong++;              /* 그리스·키릴 */
      else if (c >= 0x0500 && c <= 0x07FF) strong++;              /* 히브리·아랍 등 */
      else if (c >= 0x00C0 && c <= 0x00FF && c !== 0xD7 && c !== 0xF7) weak++; /* Latin-1 보충 문자 (é·ü 등) */
    }
    if (strong >= 2) return true;
    if (strong >= 1 && hangul >= 1) return true;
    if (strong >= 1 && hangul === 0 && asciiLetters === 0) return true;
    if (weak >= 2 && hangul >= 1) return true;
    return false;
  }

  function encodingLabel(enc) {
    var e = String(enc || '').toLowerCase();
    if (e === 'utf-8') return 'UTF-8';
    if (e === 'utf-16le') return 'UTF-16 LE';
    if (e === 'utf-16be') return 'UTF-16 BE';
    if (e === 'euc-kr' || e === 'cp949') return 'EUC-KR(CP949)';
    return e ? e.toUpperCase() : '알 수 없음';
  }

  /* ---------------- 구분자 파서 (CSV / TSV) ---------------- */

  /** 첫 줄 기준으로 , \t ; | 중 가장 많이 나온 구분자를 고른다 (따옴표 밖만 셈) */
  function detectDelimiter(text) {
    var s = stripBom(String(text || ''));
    var counts = { ',': 0, '\t': 0, ';': 0, '|': 0 };
    var inQuotes = false;
    var lines = 0;
    for (var i = 0; i < s.length; i++) {
      var ch = s[i];
      if (ch === '"') {
        if (inQuotes && s[i + 1] === '"') { i++; continue; }
        inQuotes = !inQuotes;
        continue;
      }
      if (!inQuotes) {
        if (ch === '\n') {
          lines++;
          if (lines >= 1) break; /* 첫 레코드만 본다 */
        } else if (ch === '\r') {
          /* CRLF/CR 무시 */
        } else if (Object.prototype.hasOwnProperty.call(counts, ch)) {
          counts[ch]++;
        }
      }
    }
    var best = ',';
    var bestN = -1;
    [',', '\t', ';', '|'].forEach(function (d) {
      if (counts[d] > bestN) { bestN = counts[d]; best = d; }
    });
    return best;
  }

  /**
   * RFC 4180 스타일 구분자 파서.
   * 따옴표로 감싼 필드 안의 구분자·줄바꿈·"" 이스케이프를 처리한다.
   * @returns {string[][]}
   */
  function parseDelimited(text, delimiter) {
    var s = stripBom(String(text == null ? '' : text));
    var delim = delimiter || ',';
    var rows = [];
    var row = [];
    var field = '';
    var inQuotes = false;
    var i = 0;
    var n = s.length;
    var fieldStarted = false;

    function pushRow() {
      row.push(field);
      field = '';
      fieldStarted = false;
      rows.push(row);
      row = [];
    }

    while (i < n) {
      var ch = s[i];
      if (inQuotes) {
        if (ch === '"') {
          if (s[i + 1] === '"') { field += '"'; i += 2; continue; }
          inQuotes = false;
          i++;
          continue;
        }
        field += ch;
        i++;
        continue;
      }
      if (ch === '"' && field === '' && !fieldStarted) {
        inQuotes = true;
        fieldStarted = true;
        i++;
        continue;
      }
      if (ch === delim) {
        row.push(field);
        field = '';
        fieldStarted = false;
        i++;
        continue;
      }
      if (ch === '\r' || ch === '\n') {
        if (ch === '\r' && s[i + 1] === '\n') i += 2;
        else i++;
        pushRow();
        continue;
      }
      field += ch;
      i++;
    }
    /* 마지막 줄 처리: 내용이 남아 있거나 필드가 하나라도 시작된 경우 */
    if (field !== '' || row.length > 0 || fieldStarted) {
      pushRow();
    }
    /* 빈 문자열 입력 → 빈 배열 */
    if (rows.length === 1 && rows[0].length === 1 && rows[0][0] === '') return [];
    return rows;
  }

  function isBlankRow(row) {
    if (!row) return true;
    for (var i = 0; i < row.length; i++) {
      var v = row[i];
      if (v != null && String(v).trim() !== '') return false;
    }
    return true;
  }

  /** 모든 행을 문자열 배열로 바꾸고 열 수를 맞춘다. */
  function normalizeRows(rows) {
    var out = [];
    var width = 0;
    var i, j;
    for (i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (!r) continue;
      var arr = [];
      for (j = 0; j < r.length; j++) {
        var v = r[j];
        arr.push(v == null ? '' : String(v));
      }
      if (arr.length > width) width = arr.length;
      out.push(arr);
    }
    for (i = 0; i < out.length; i++) {
      while (out[i].length < width) out[i].push('');
    }
    return out;
  }

  function tableWidth(rows) {
    var w = 0;
    for (var i = 0; i < rows.length; i++) {
      if (rows[i] && rows[i].length > w) w = rows[i].length;
    }
    return w;
  }

  /* ---------------- JSON ↔ 표 ---------------- */

  function stringifyCell(v) {
    if (v == null) return '';
    if (typeof v === 'string') return v;
    if (typeof v === 'number' || typeof v === 'boolean') return String(v);
    try { return JSON.stringify(v); } catch (e) { return String(v); }
  }

  /**
   * JSON 문자열을 2차원 표(문자열 행)로 바꾼다.
   * - 객체 배열 → 키 합집합을 열로
   * - 배열 배열 → 그대로
   * - 원시값 배열 → 1열
   * - 객체 하나 → [키, 값] 2열 표
   * @returns {{rows: string[][]}}
   */
  function parseJsonToRows(text) {
    var data;
    try {
      data = JSON.parse(stripBom(String(text || '')));
    } catch (e) {
      throw new Error('JSON 형식이 올바르지 않습니다. (' + e.message + ')');
    }
    if (data == null) return { rows: [] };
    if (Array.isArray(data)) {
      if (data.length === 0) return { rows: [] };
      var allObjects = data.every(function (el) { return el && typeof el === 'object' && !Array.isArray(el) && !(el instanceof Date); });
      if (allObjects) {
        var keys = [];
        var seen = Object.create(null);
        data.forEach(function (obj) {
          Object.keys(obj).forEach(function (k) {
            if (!seen[k]) { seen[k] = true; keys.push(k); }
          });
        });
        var rows = [keys.slice()];
        data.forEach(function (obj) {
          rows.push(keys.map(function (k) {
            return Object.prototype.hasOwnProperty.call(obj, k) ? stringifyCell(obj[k]) : '';
          }));
        });
        return { rows: rows };
      }
      var arrays = data.map(function (el) {
        if (Array.isArray(el)) return el.map(stringifyCell);
        if (el && typeof el === 'object') {
          /* 객체와 원시값이 섞인 경우: 객체는 키=값 문자열로 */
          return [stringifyCell(el)];
        }
        return [stringifyCell(el)];
      });
      return { rows: arrays };
    }
    if (typeof data === 'object') {
      var kv = [['키', '값']];
      Object.keys(data).forEach(function (k) {
        kv.push([k, stringifyCell(data[k])]);
      });
      return { rows: kv };
    }
    return { rows: [[stringifyCell(data)]] };
  }

  /** 헤더 이름 중복·빈칸을 정리해 JSON 키로 쓸 수 있게 만든다. */
  function uniqueKeys(header) {
    var used = Object.create(null);
    return (header || []).map(function (h, i) {
      var base = String(h == null ? '' : h).trim();
      if (!base) base = '열' + columnLetter(i);
      var key = base;
      var n = 2;
      while (used[key]) { key = base + '_' + n; n++; }
      used[key] = true;
      return key;
    });
  }

  /**
   * 표를 JSON 문자열로 바꾼다. 헤더가 있으면 객체 배열, 없으면 배열의 배열.
   * 값은 모두 문자열로 유지한다(앞자리 0 보존).
   */
  function rowsToJson(rows, headerRow, pretty) {
    var out;
    if (headerRow) {
      var keys = uniqueKeys(headerRow);
      out = rows.map(function (r) {
        var obj = {};
        for (var i = 0; i < keys.length; i++) obj[keys[i]] = r[i] == null ? '' : String(r[i]);
        return obj;
      });
    } else {
      out = rows.map(function (r) { return r.slice(); });
    }
    return pretty ? JSON.stringify(out, null, 2) : JSON.stringify(out);
  }

  /* ---------------- CSV / TSV 직렬화 ---------------- */

  function csvEscape(value, delim) {
    var s = value == null ? '' : String(value);
    var needsQuote = s.indexOf(delim) !== -1 || s.indexOf('"') !== -1 || s.indexOf('\n') !== -1 ||
      s.indexOf('\r') !== -1 || /^\s|\s$/.test(s);
    if (!needsQuote) return s;
    return '"' + s.replace(/"/g, '""') + '"';
  }

  /** CSV 문자열 (줄바꿈은 엑셀 호환 CRLF). BOM은 붙이지 않는다. */
  function toCSV(rows, delimiter) {
    var delim = delimiter || ',';
    return rows.map(function (r) {
      return r.map(function (v) { return csvEscape(v, delim); }).join(delim);
    }).join('\r\n');
  }

  /** TSV 문자열 — 셀 안의 탭·줄바꿈은 공백으로 바꿔 열이 밀리지 않게 한다. */
  function toTSV(rows) {
    return rows.map(function (r) {
      return r.map(function (v) {
        return String(v == null ? '' : v).replace(/[\t\r\n]+/g, ' ');
      }).join('\t');
    }).join('\r\n');
  }

  /* ---------------- 값 해석 (정렬용) ---------------- */

  function parseNumberLoose(s) {
    var t = String(s == null ? '' : s).trim();
    if (!t) return null;
    if (!/^[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?$/.test(t) && !/^[-+]?\.\d+$/.test(t)) return null;
    var n = Number(t.replace(/,/g, ''));
    return isFinite(n) ? n : null;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function parseDateLoose(s) {
    var t = String(s == null ? '' : s).trim();
    if (!t) return null;
    var m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
    if (!m) {
      m = /^(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일(?:\s*(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
    }
    if (!m) return null;
    var y = +m[1], mo = +m[2], d = +m[3];
    var hh = m[4] ? +m[4] : 0, mm = m[5] ? +m[5] : 0, ss = m[6] ? +m[6] : 0;
    if (mo < 1 || mo > 12 || d < 1 || d > 31 || hh > 23 || mm > 59 || ss > 59) return null;
    var ms = Date.UTC(y, mo - 1, d, hh, mm, ss);
    var dt = new Date(ms);
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
    return ms;
  }

  function naturalCompare(a, b) {
    var sa = String(a == null ? '' : a);
    var sb = String(b == null ? '' : b);
    if (COLLATOR) return COLLATOR.compare(sa, sb);
    return sa < sb ? -1 : (sa > sb ? 1 : 0);
  }

  /** 두 값을 숫자 → 날짜 → 자연 정렬 순으로 비교 */
  function compareValues(a, b) {
    var na = parseNumberLoose(a);
    var nb = parseNumberLoose(b);
    if (na !== null && nb !== null) {
      if (na < nb) return -1;
      if (na > nb) return 1;
      return 0;
    }
    var da = parseDateLoose(a);
    var db = parseDateLoose(b);
    if (da !== null && db !== null) {
      if (da < db) return -1;
      if (da > db) return 1;
      return 0;
    }
    return naturalCompare(a, b);
  }

  function isBlankValue(v) {
    return v == null || String(v).trim() === '';
  }

  /* ---------------- 열 정보 ---------------- */

  /**
   * 열 정보 목록을 만든다. 헤더가 있으면 헤더 이름을, 없으면 엑셀 열 문자를 이름으로 쓴다.
   * @returns {{index: number, letter: string, name: string, label: string}[]}
   */
  function buildColumns(width, headerRow, hasHeader) {
    var cols = [];
    for (var i = 0; i < width; i++) {
      var letter = columnLetter(i);
      var raw = hasHeader && headerRow ? String(headerRow[i] == null ? '' : headerRow[i]).trim() : '';
      var name = raw || ('열 ' + letter);
      cols.push({ index: i, letter: letter, name: name, label: letter + '열 · ' + name });
    }
    return cols;
  }

  /* ---------------- 표 정리 파이프라인 ---------------- */

  /**
   * @param {object} input
   *   rows: string[][]            — 헤더 포함 원본 행(문자열)
   *   hasHeader: boolean
   *   removeEmpty: boolean
   *   dedupe: boolean
   *   dedupeMode: 'all'|'column'
   *   dedupeCol: number           — 원본 열 인덱스
   *   sortCol: number|null        — 원본 열 인덱스 (null/음수 = 정렬 안 함)
   *   sortDir: 'asc'|'desc'
   *   filterText: string
   *   excludedCols: number[]|object — 제외할 원본 열 인덱스
   */
  function processTable(input) {
    var rows0 = normalizeRows(input.rows || []);
    var width = tableWidth(rows0);
    var hasHeader = !!input.hasHeader;
    var headerOriginal = null;
    var data = rows0;
    if (hasHeader && rows0.length > 0) {
      headerOriginal = rows0[0].slice();
      data = rows0.slice(1);
    }
    var excluded = {};
    (input.excludedCols || []).forEach(function (c) { excluded[c] = true; });

    var colIndices = [];
    for (var c = 0; c < width; c++) if (!excluded[c]) colIndices.push(c);

    function project(row) {
      return colIndices.map(function (idx) { return row[idx] == null ? '' : row[idx]; });
    }

    var header = headerOriginal ? project(headerOriginal) : null;
    var sourceRows = data.length;

    /* 1. 빈 행 제거 */
    var emptyRemoved = 0;
    var work = [];
    for (var i = 0; i < data.length; i++) {
      var pr = project(data[i]);
      if (input.removeEmpty && isBlankRow(pr)) { emptyRemoved++; continue; }
      work.push(pr);
    }

    /* 2. 중복 행 제거 */
    var duplicatesRemoved = 0;
    if (input.dedupe) {
      var seen = Object.create(null);
      var deduped = [];
      var colPos = -1;
      if (input.dedupeMode === 'column') {
        colPos = colIndices.indexOf(Number(input.dedupeCol));
      }
      for (var d = 0; d < work.length; d++) {
        var r = work[d];
        var key;
        if (colPos >= 0) key = '\u0000' + r[colPos];
        else key = r.join('\u0001');
        if (seen[key]) { duplicatesRemoved++; continue; }
        seen[key] = true;
        deduped.push(r);
      }
      work = deduped;
    }

    /* 3. 검색/필터 */
    var filteredOut = 0;
    var query = String(input.filterText == null ? '' : input.filterText).trim().toLowerCase();
    if (query) {
      var kept = [];
      for (var f = 0; f < work.length; f++) {
        var hit = false;
        var rr = work[f];
        for (var k = 0; k < rr.length; k++) {
          if (String(rr[k]).toLowerCase().indexOf(query) !== -1) { hit = true; break; }
        }
        if (hit) kept.push(rr); else filteredOut++;
      }
      work = kept;
    }

    /* 4. 정렬 */
    var sortPos = input.sortCol == null || input.sortCol === '' ? -1 : colIndices.indexOf(Number(input.sortCol));
    if (sortPos >= 0) {
      var dir = input.sortDir === 'desc' ? -1 : 1;
      var decorated = work.map(function (row, idx) { return { row: row, idx: idx }; });
      decorated.sort(function (a, b) {
        var va = a.row[sortPos], vb = b.row[sortPos];
        var ea = isBlankValue(va), eb = isBlankValue(vb);
        if (ea && eb) return a.idx - b.idx;
        if (ea) return 1;  /* 빈 값은 항상 끝으로 */
        if (eb) return -1;
        var cmp = compareValues(va, vb);
        if (cmp === 0) return a.idx - b.idx; /* 안정 정렬 */
        return cmp * dir;
      });
      work = decorated.map(function (x) { return x.row; });
    }

    var resultCols = colIndices.length;
    var hiddenRows = work.length;
    return {
      header: header,
      rows: work,
      colIndices: colIndices,
      headerOriginal: headerOriginal,
      stats: {
        sourceRows: sourceRows,
        sourceCols: width,
        resultRows: hiddenRows,
        resultCols: resultCols,
        emptyRemoved: emptyRemoved,
        duplicatesRemoved: duplicatesRemoved,
        filteredOut: filteredOut,
        hasHeader: hasHeader
      }
    };
  }

  /** 제외 열을 뺀 결과를 실제 출력용 행 목록(헤더 포함 여부)으로 만든다. */
  function toOutputRows(result, includeHeader) {
    var out = [];
    if (includeHeader && result.header) out.push(result.header.slice());
    for (var i = 0; i < result.rows.length; i++) out.push(result.rows[i].slice());
    return out;
  }

  var api = {
    MAX_PREVIEW_ROWS: MAX_PREVIEW_ROWS,
    MAX_FILE_BYTES: MAX_FILE_BYTES,
    stripBom: stripBom,
    columnLetter: columnLetter,
    sanitizeFileName: sanitizeFileName,
    getExtension: getExtension,
    baseName: baseName,
    formatBytes: formatBytes,
    detectEncoding: detectEncoding,
    decodeBytes: decodeBytes,
    looksLikeMojibake: looksLikeMojibake,
    encodingLabel: encodingLabel,
    detectDelimiter: detectDelimiter,
    parseDelimited: parseDelimited,
    isBlankRow: isBlankRow,
    normalizeRows: normalizeRows,
    tableWidth: tableWidth,
    parseJsonToRows: parseJsonToRows,
    uniqueKeys: uniqueKeys,
    rowsToJson: rowsToJson,
    csvEscape: csvEscape,
    toCSV: toCSV,
    toTSV: toTSV,
    parseNumberLoose: parseNumberLoose,
    parseDateLoose: parseDateLoose,
    naturalCompare: naturalCompare,
    compareValues: compareValues,
    buildColumns: buildColumns,
    processTable: processTable,
    toOutputRows: toOutputRows
  };

  root.SheetCore = api;
})(typeof window !== 'undefined' ? window : this);
