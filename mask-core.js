/* modudot 엑셀·CSV 변환기 — 엑셀·CSV 개인정보 자동 마스킹 정리기 순수 함수 코어
 * 브라우저 전역(window.MaskCore)으로 동작한다. 네트워크·저장소·DOM 코드 없음.
 * 담당: 전화번호·이메일·주민등록번호·카드번호·계좌번호 패턴 감지와 열별 자동 판별,
 *       부분 마스킹(010-****-5678 · ho***@example.com · 990101-1****** 등)·전체 가리기,
 *       전/후 변경 목록과 유형별 통계, 내장 예시 표.
 * 입력한 표 내용은 이 파일 안에서만 다뤄지며 어디에도 전송·저장하지 않는다.
 */
(function (root) {
  'use strict';

  var MAX_FILE_BYTES = 10 * 1024 * 1024; /* 10MB */
  var MAX_ROWS = 20000;
  var PREVIEW_ROWS = 100;
  var CHANGES_PREVIEW = 50;
  var DETECT_RATIO = 0.3;               /* 열 안 비어 있지 않은 값 중 이 비율 이상이 패턴과 맞으면 그 유형으로 제안 */

  var TYPES = [
    { key: 'rrn', label: '주민등록번호' },
    { key: 'card', label: '카드번호' },
    { key: 'phone', label: '전화번호' },
    { key: 'email', label: '이메일' },
    { key: 'account', label: '계좌번호' }
  ];
  var TYPE_LABEL = { full: '전체 가리기' };
  TYPES.forEach(function (t) { TYPE_LABEL[t.key] = t.label; });

  var RE = {
    rrn: /^\d{6}[- ]?[1-8]\d{6}$/,
    card: /^(?:\d{4}[- ]?\d{4}[- ]?\d{4}[- ]?\d{4}|\d{4}[- ]?\d{6}[- ]?\d{5})$/,
    mobile: /^01[016789][-.\s]?\d{3,4}[-.\s]?\d{4}$/,
    landline: /^0[2-9]\d?[-.\s]\d{3,4}[-.\s]\d{4}$/,
    email: /^[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)+$/,
    account: /^\d{2,7}(?:-\d{2,7}){1,3}$/
  };

  function has(obj, key) { return Object.prototype.hasOwnProperty.call(obj, key); }
  function normText(v) { return String(v == null ? '' : v).replace(/\u00a0/g, ' '); }
  function digitsOf(s) { return String(s).replace(/\D/g, ''); }

  function isBlankRow(row) {
    if (!row) return true;
    for (var i = 0; i < row.length; i++) {
      if (row[i] != null && String(row[i]).trim() !== '') return false;
    }
    return true;
  }
  function widthOf(rows) {
    var w = 0;
    for (var i = 0; i < rows.length; i++) if (rows[i] && rows[i].length > w) w = rows[i].length;
    return w;
  }

  /** 셀 값 하나가 어떤 개인정보 유형인지 (우선순위: 주민번호 → 카드 → 전화 → 이메일 → 계좌). */
  function detectType(value) {
    var s = normText(value).trim();
    if (!s) return null;
    if (RE.rrn.test(s)) return 'rrn';
    if (RE.card.test(s)) return 'card';
    if (RE.mobile.test(s) || RE.landline.test(s)) return 'phone';
    if (RE.email.test(s)) return 'email';
    if (RE.account.test(s)) {
      var d = digitsOf(s);
      if (d.length >= 10 && d.length <= 16) return 'account';
    }
    return null;
  }

  /* ---------------- 마스킹 ---------------- */

  /** 문자열 안의 숫자 중 앞 keepFront 개와 뒤 keepBack 개를 남기고 나머지를 *로 바꾼다(구분 기호 유지). */
  function maskDigitsInPlace(text, keepFront, keepBack) {
    var total = digitsOf(text).length;
    var maskFrom = keepFront;
    var maskTo = total - keepBack; /* exclusive */
    var out = '';
    var di = 0;
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i);
      if (ch >= '0' && ch <= '9') {
        out += (di >= maskFrom && di < maskTo) ? '*' : ch;
        di++;
      } else {
        out += ch;
      }
    }
    return out;
  }

  function maskPhone(s) {
    var t = normText(s).trim();
    var d = digitsOf(t);
    var keepFront = d.indexOf('01') === 0 ? 3 : (d.indexOf('02') === 0 ? 2 : 3);
    return maskDigitsInPlace(t, keepFront, 4);
  }

  function maskEmail(s) {
    var t = normText(s).trim();
    var at = t.indexOf('@');
    if (at < 0) return fullMask(t);
    var local = t.slice(0, at);
    var domain = t.slice(at + 1);
    var keep = local.length > 2 ? 2 : Math.min(1, local.length);
    return local.slice(0, keep) + '***@' + domain;
  }

  function maskRrn(s) {
    var d = digitsOf(normText(s));
    return d.slice(0, 6) + '-' + d.charAt(6) + '******';
  }

  function maskCard(s) {
    var t = normText(s).trim();
    return maskDigitsInPlace(t, 4, 4);
  }

  function maskAccount(s) {
    var t = normText(s).trim();
    return maskDigitsInPlace(t, 3, 4);
  }

  /** 전체 가리기 — 하이픈(-)과 공백은 모양만 남기고 나머지 글자를 모두 *로 바꾼다. (010-1234-5678 → ***-****-****) */
  function fullMask(s) {
    return normText(s).replace(/[^\s-]/g, '*');
  }

  /**
   * 값 하나를 유형·방식에 따라 마스킹한다.
   * @param {string} value
   * @param {string} type 'phone'|'email'|'rrn'|'card'|'account'
   * @param {string} mode 'partial'|'full'
   */
  function maskValue(value, type, mode) {
    var raw = normText(value);
    if (raw.trim() === '') return raw;
    if (mode === 'full') return fullMask(raw);
    switch (type) {
      case 'rrn': return maskRrn(raw);
      case 'card': return maskCard(raw);
      case 'phone': return maskPhone(raw);
      case 'email': return maskEmail(raw);
      case 'account': return maskAccount(raw);
      default: return raw;
    }
  }

  /* ---------------- 열 자동 감지 ---------------- */

  /**
   * 열마다 유형별 일치 건수를 세고 제안 유형을 정한다.
   * @returns {Array<{index:number, label:string, nonEmpty:number, counts:Object, best:string|null, matched:number, ratio:number, suggested:boolean}>}
   */
  function detectColumns(rows, hasHeader) {
    var width = widthOf(rows);
    var start = hasHeader ? 1 : 0;
    var header = hasHeader && rows[0] ? rows[0] : [];
    var out = [];
    var c, r, i;
    for (c = 0; c < width; c++) {
      var counts = { rrn: 0, card: 0, phone: 0, email: 0, account: 0 };
      var nonEmpty = 0;
      for (r = start; r < rows.length; r++) {
        var row = rows[r] || [];
        var s = normText(row[c]).trim();
        if (!s) continue;
        nonEmpty++;
        var t = detectType(s);
        if (t) counts[t]++;
      }
      var best = null, matched = 0;
      TYPES.forEach(function (tt) {
        if (counts[tt.key] > matched) { matched = counts[tt.key]; best = tt.key; }
      });
      var ratio = nonEmpty ? matched / nonEmpty : 0;
      var label = hasHeader ? normText(header[c] != null ? header[c] : '').trim() || ('열 ' + (c + 1)) : ('열 ' + (c + 1));
      out.push({
        index: c, label: label, nonEmpty: nonEmpty, counts: counts,
        best: matched > 0 ? best : null, matched: matched, ratio: ratio,
        suggested: matched >= 1 && ratio >= DETECT_RATIO
      });
    }
    return out;
  }

  /**
   * config: { colIndex: {type:'phone'|...|'auto'|'none', mode:'partial'|'full'} }
   * 표를 복사해 마스킹한 결과와 변경 목록·통계를 돌려준다.
   */
  function applyMask(rows, hasHeader, config, detections) {
    var width = widthOf(rows);
    var start = hasHeader ? 1 : 0;
    var det = detections || detectColumns(rows, hasHeader);
    var out = rows.map(function (r) { return (r || []).map(function (v) { return normText(v); }); });
    var changes = [];
    var byType = { rrn: 0, card: 0, phone: 0, email: 0, account: 0 };
    var columns = [];
    var c, r;

    for (c = 0; c < width; c++) {
      var cfg = config && has(config, c) ? config[c] : null;
      if (!cfg) continue;
      var type = cfg.type;
      if (type === 'auto') {
        var d = det[c];
        type = d && d.suggested ? d.best : null;
      }
      var mode = cfg.mode === 'full' ? 'full' : 'partial';
      /* 전체 가리기는 유형과 관계없이 열 전체를 가린다. 부분 마스킹은 유형이 있어야 한다. */
      if (mode === 'partial') {
        if (!type || type === 'none' || !has(TYPE_LABEL, type)) continue;
      } else if (type === 'none') {
        type = 'full';
      }
      columns.push(c);
      var colLabel = det[c] ? det[c].label : ('열 ' + (c + 1));

      for (r = start; r < rows.length; r++) {
        var row = rows[r] || [];
        var raw = normText(row[c]);
        if (raw.trim() === '') continue;
        if (mode === 'partial' && detectType(raw) !== type) continue;
        var masked = maskValue(raw, type, mode);
        if (masked === raw) continue;
        out[r][c] = masked;
        byType[type]++;
        changes.push({ row: r + 1, rowIndex: r, col: c, colLabel: colLabel, type: type, before: raw, after: masked });
      }
    }

    return {
      rows: out,
      changes: changes,
      stats: {
        cells: changes.length,
        columns: columns.length,
        columnIndexes: columns,
        byType: byType,
        dataRows: Math.max(0, rows.length - start)
      }
    };
  }

  /** 결과 CSV·XLSX용 행 — 헤더가 있으면 첫 행에 열 이름을 넣는다. */
  function toOutputRows(masked) {
    return masked.rows.map(function (r) { return r.slice(); });
  }

  /* ---------------- 내장 예시 (가상의 연락처 명단 — 전부 허구 값) ---------------- */

  var SAMPLE_NAME = '예시-연락처-명단.csv';
  var SAMPLE_HEADER = '이름,휴대폰,이메일,주민번호,카드번호,계좌번호,부서,메모';
  var SAMPLE_CSV = SAMPLE_HEADER + '\n' + [
    '홍길동,010-1234-5678,hong.gildong@example.com,990101-1234567,1234-5678-9012-3456,110-123-456789,가나팀,신규 입사',
    '김가나,010-1234-5678,hong.gildong@example.com,990101-1234567,1234-5678-9012-3456,110-123-456789,다라팀,정기 발송',
    '박다라,010-1234-5678,hong.gildong@example.com,990101-1234567,1234-5678-9012-3456,110-123-456789,다라팀,',
    '최마바,010-1234-5678,hong.gildong@example.com,990101-1234567,1234-5678-9012-3456,110-123-456789,마바팀,연락처 확인'
  ].join('\n') + '\n';

  var api = {
    MAX_FILE_BYTES: MAX_FILE_BYTES,
    MAX_ROWS: MAX_ROWS,
    PREVIEW_ROWS: PREVIEW_ROWS,
    CHANGES_PREVIEW: CHANGES_PREVIEW,
    DETECT_RATIO: DETECT_RATIO,
    TYPES: TYPES,
    TYPE_LABEL: TYPE_LABEL,
    SAMPLE_NAME: SAMPLE_NAME,
    SAMPLE_CSV: SAMPLE_CSV,
    isBlankRow: isBlankRow,
    widthOf: widthOf,
    detectType: detectType,
    detectColumns: detectColumns,
    maskPhone: maskPhone,
    maskEmail: maskEmail,
    maskRrn: maskRrn,
    maskCard: maskCard,
    maskAccount: maskAccount,
    fullMask: fullMask,
    maskValue: maskValue,
    applyMask: applyMask,
    toOutputRows: toOutputRows
  };

  root.MaskCore = api;
})(typeof window !== 'undefined' ? window : this);
