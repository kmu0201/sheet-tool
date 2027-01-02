/* modudot 카드 명세서 소비 해부기 — 순수 함수 코어
 * 브라우저 전역(window.CardCore)으로 동작한다. 네트워크·저장소·DOM 코드 없음.
 * 담당: 열 자동 매핑(날짜·가맹점·금액·할부/구분), 금액·날짜 해석,
 *       규칙 기반 자동 분류(고정비·식비/카페/편의점·교통/주유·쇼핑/의류·일회성 큰 지출·반복 결제/구독 의심·기타),
 *       반복 결제 묶음(비슷한 금액+가맹점)과 주기 계산, 카테고리 비중·총액 집계, 정리된 CSV 행 생성.
 * 카드 명세서 내용은 이 파일 안에서만 다뤄지며 어디에도 전송·저장하지 않는다.
 */
(function (root) {
  'use strict';

  var DEFAULT_THRESHOLD = 150000;      /* 기본 일회성 큰 지출 기준 금액(원) */
  var AVG_MULTIPLIER = 3;              /* 평균 결제 금액의 3배 이상이면 큰 지출 */
  var SIMILAR_RATE = 0.03;             /* 반복 결제: 비슷한 금액 ±3% */
  var SIMILAR_FLOOR = 500;             /* 또는 ±500원 */
  var MAX_FILE_BYTES = 10 * 1024 * 1024; /* 10MB */
  var MAX_ROWS = 20000;
  var PREVIEW_ROWS = 100;

  var CATEGORIES = [
    { key: 'fixed', label: '고정비', desc: '통신·구독·보험·관리비·공과금 등 매달 나가는 돈' },
    { key: 'food', label: '식비/카페/편의점', desc: '외식·배달·커피·편의점' },
    { key: 'transport', label: '교통/주유', desc: '주유·대중교통·택시·주차·통행료' },
    { key: 'shopping', label: '쇼핑/의류', desc: '의류·잡화·온라인 쇼핑·마트' },
    { key: 'big', label: '일회성 큰 지출', desc: '기준 금액 이상 또는 평균 결제 금액의 3배 이상' },
    { key: 'repeat', label: '반복 결제/구독 의심', desc: '같은 가맹점·비슷한 금액이 다른 날 2회 이상' },
    { key: 'other', label: '기타', desc: '규칙에 걸리지 않은 지출' }
  ];
  var CATEGORY_LABEL = {};
  CATEGORIES.forEach(function (c) { CATEGORY_LABEL[c.key] = c.label; });

  /* 열 이름(헤더)에서 역할을 찾는 정규식 */
  var RX = {
    date: /(이용일|거래일|승인일|결제일|사용일|매출일|이용일시|거래일시|일자|날짜|date)/i,
    merchant: /(가맹점|이용점|상호|이용처|사용처|업체|매장|merchant|store)/i,
    amount: /(이용금액|승인금액|결제금액|청구금액|사용금액|이용액|승인액|결제액|사용액|금액|amount)/i,
    type: /(할부|구분|결제방법|결제수단|결제방식|거래구분|승인구분|type|installment)/i
  };
  var RX_AMOUNT_EXCLUDE = /(수수료|부가세|세액|포인트|한도|잔액|개월|할부금|이자)/;
  var RX_TYPE_VALUE = /(일시불|할부|취소|환불|승인|결제|개월)/;
  var RX_CANCEL = /(취소|환불)/;
  var RX_INSTALLMENT = /(할부|개월)/;

  /* ---------------- 가맹점 규칙 키워드 ---------------- */

  var FIXED_KEYWORDS = [
    /* 통신·인터넷 */
    '통신', '통신요금', 'skt', 'kt', 'lgu', 'lg u+', '유플러스', '알뜰폰', '인터넷', 'iptv', '와이파이', '휴대폰',
    /* 구독 서비스 */
    '구독', '정기결제', '넷플릭스', 'netflix', '유튜브프리미엄', '유튜브', 'youtube', '스포티파이', 'spotify',
    '왓챠', '티빙', '웨이브', '디즈니', '애플뮤직', '멜론', '밀리의서재', '윌라', '챗gpt', 'chatgpt', '노션',
    '어도비', 'adobe', '마이크로소프트', '오피스365',
    /* 보험 */
    '보험', '삼성화재', '현대해상', 'db손해', 'kb손해', '메리츠', '한화손해', '교보생명', '삼성생명', '한화생명',
    /* 관리비·공과금·세금 */
    '관리비', '아파트', '전기요금', '한국전력', '한전', '도시가스', '가스요금', '수도요금', '상수도',
    '건강보험료', '국민연금', '재산세', '자동차세'
  ];

  var FOOD_KEYWORDS = [
    '스타벅스', '투썸', '이디야', '메가커피', '컴포즈', '빽다방', '커피', '카페', '파리바게뜨', '뚜레쥬르',
    '배달의민족', '배민', '요기요', '쿠팡이츠', '김밥', '한솥', '도시락', '교촌', '치킨', '피자',
    '맥도날드', '버거킹', '롯데리아', '서브웨이', '샐러디', '분식', '떡볶이', '초밥', '스시', '식당', '밥집',
    '편의점', 'gs25', 'cu', '세븐일레븐', '이마트24', '미니스톱'
  ];

  var TRANSPORT_KEYWORDS = [
    '주유', '주유소', 'gs칼텍스', '칼텍스', 's-oil', '에쓰오일', 'sk에너지', '현대오일뱅크', '오일뱅크',
    '주차', '코레일', 'ktx', 'srt', '고속버스', '버스', '지하철', '티머니', 't머니', '캐시비', '택시',
    '카카오t', '우버', '따릉이', '하이패스', '통행료', '톨게이트', '렌터카'
  ];

  var SHOPPING_KEYWORDS = [
    '무신사', '올리브영', '다이소', '네이버쇼핑', '유니클로', '자라', 'zara', 'h&m', '이마트', '홈플러스',
    '롯데마트', '코스트코', '쿠팡', '11번가', 'g마켓', '옥션', 'ssg', '백화점', '롯데백화점', '신세계',
    '현대백화점', '아울렛', '쇼핑', '의류', '패션', '신발', '가방', '잡화', '나이키', '아디다스', 'abc마트',
    '지그재그', '29cm', 'w컨셉', '화장품'
  ];

  /* ---------------- 인코딩·문자열 유틸 ---------------- */

  function str(v) { return v == null ? '' : String(v); }

  function collapse(s) { return str(s).replace(/\s+/g, ' ').trim(); }

  /** 가맹점 묶음용 정규화: 소문자·공백 정리·법인 표기 제거 */
  function normalizeMerchant(name) {
    return collapse(str(name).toLowerCase()
      .replace(/\(주\)|\(유\)|주식회사|유한회사|㈜/g, ' ')
      .replace(/[·•]/g, ' '));
  }

  /** 키워드 하나가 가맹점 이름에 있는지 — 한글은 부분 일치, 영문·숫자는 낱말 단위 일치 */
  function hasKeyword(name, kw) {
    var lower = str(name).toLowerCase();
    var k = str(kw).toLowerCase();
    if (!k) return false;
    if (/^[0-9a-z&+.\- ]+$/.test(k)) {
      var spaced = ' ' + lower.replace(/[^0-9a-z]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ';
      var ks = k.replace(/[^0-9a-z]+/g, ' ').replace(/\s+/g, ' ').trim();
      if (!ks) return false;
      if (spaced.indexOf(' ' + ks + ' ') !== -1) return true;
      if (ks.length >= 4 && spaced.replace(/ /g, '').indexOf(ks.replace(/ /g, '')) !== -1) return true;
      return false;
    }
    var compact = lower.replace(/[^0-9a-z가-힣]/g, '');
    var kc = k.replace(/[^0-9a-z가-힣]/g, '');
    return kc.length > 0 && compact.indexOf(kc) !== -1;
  }

  function matchKeyword(name, list) {
    for (var i = 0; i < list.length; i++) {
      if (hasKeyword(name, list[i])) return list[i];
    }
    return null;
  }

  /* ---------------- 값 해석 ---------------- */

  /** 금액 문자열 → 숫자(원). '1,290,000원' '₩12,900' '-54,000' '(54,000)' '△54,000' 지원. 실패 시 null */
  function parseAmount(v) {
    if (typeof v === 'number') return isFinite(v) ? v : null;
    var s = collapse(v).replace(/[\u00a0]/g, ' ');
    if (!s) return null;
    var neg = false;
    if (/^\(.*\)$/.test(s)) { neg = true; s = s.slice(1, -1); }
    if (/^[-△▲]/.test(s)) { neg = true; s = s.replace(/^[-△▲]\s*/, ''); }
    s = s.replace(/[₩원\s,]/g, '');
    if (!/^\d+(?:\.\d+)?$/.test(s)) return null;
    var n = Number(s);
    if (!isFinite(n)) return null;
    if (neg) n = -n;
    return n;
  }

  function utcMs(y, mo, d) {
    if (y < 1900 || y > 2200 || mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    var ms = Date.UTC(y, mo - 1, d);
    var dt = new Date(ms);
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
    return ms;
  }

  /** 날짜 문자열(또는 Date) → UTC 자정 ms. '2026-12-01' '2026.12.1' '2026/12/01' '20261201' '2026년 12월 1일' '12/01' 지원 */
  function parseDateValue(v) {
    if (v instanceof Date) {
      if (isNaN(v.getTime())) return null;
      return utcMs(v.getFullYear(), v.getMonth() + 1, v.getDate());
    }
    var s = collapse(v);
    if (!s) return null;
    var m = /^(\d{4})[-./](\d{1,2})[-./](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2})?)?$/.exec(s);
    if (m) return utcMs(+m[1], +m[2], +m[3]);
    m = /^(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일/.exec(s);
    if (m) return utcMs(+m[1], +m[2], +m[3]);
    m = /^(\d{4})(\d{2})(\d{2})$/.exec(s);
    if (m) return utcMs(+m[1], +m[2], +m[3]);
    m = /^(\d{1,2})[-./](\d{1,2})$/.exec(s);
    if (m) return utcMs(new Date().getFullYear(), +m[1], +m[2]);
    return null;
  }

  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function formatDate(ms) {
    if (ms === null || ms === undefined) return '';
    var d = new Date(ms);
    return d.getUTCFullYear() + '-' + pad2(d.getUTCMonth() + 1) + '-' + pad2(d.getUTCDate());
  }

  function isCanceled(typeText) { return RX_CANCEL.test(str(typeText)); }
  function isInstallment(typeText) {
    var t = str(typeText);
    if (isCanceled(t)) return false;
    return RX_INSTALLMENT.test(t);
  }

  /* ---------------- 열 매핑 ---------------- */

  function columnLetter(index) {
    var n = Math.max(0, Math.floor(Number(index) || 0));
    var out = '';
    do {
      out = String.fromCharCode(65 + (n % 26)) + out;
      n = Math.floor(n / 26) - 1;
    } while (n >= 0);
    return out;
  }

  function tableWidth(rows) {
    var w = 0;
    (rows || []).forEach(function (r) { if (r && r.length > w) w = r.length; });
    return w;
  }

  function isBlankRow(r) {
    if (!r) return true;
    for (var i = 0; i < r.length; i++) if (collapse(r[i]) !== '') return false;
    return true;
  }

  /** 첫 행이 열 이름(헤더)인지 추정 — 헤더 낱말이 있으면 헤더, 날짜+숫자가 섞여 있으면 데이터 */
  function detectHeaderRow(rows) {
    if (!rows || !rows.length) return true;
    var first = rows[0] || [];
    var hit = 0, numeric = 0, dateish = 0;
    first.forEach(function (v) {
      var s = collapse(v);
      if (!s) return;
      if (RX.date.test(s) || RX.merchant.test(s) || RX.amount.test(s) || RX.type.test(s)) hit++;
      if (parseAmount(s) !== null) numeric++;
      else if (parseDateValue(s) !== null) dateish++;
    });
    if (hit > 0) return true;
    if (numeric >= 1 && dateish >= 1) return false;
    return true;
  }

  /**
   * 열 자동 매핑 — 헤더 이름 점수 + 실제 값 성격(날짜/숫자/텍스트/일시불·할부) 점수로 역할별 열을 고른다.
   * @returns {{date:number, merchant:number, amount:number, type:number}} 열 인덱스, 못 찾으면 -1
   */
  function autoMap(rows, hasHeader) {
    var width = tableWidth(rows);
    var header = (hasHeader && rows && rows[0]) ? rows[0] : [];
    var start = hasHeader ? 1 : 0;
    var scores = { date: [], merchant: [], amount: [], type: [] };
    for (var c = 0; c < width; c++) {
      var name = collapse(header[c]);
      var vals = [];
      for (var i = start; i < rows.length && vals.length < 40; i++) {
        var v = rows[i] && rows[i][c];
        if (v != null && collapse(v) !== '') vals.push(collapse(v));
      }
      var n = vals.length || 1;
      var dateN = 0, numN = 0, typeN = 0, textN = 0;
      vals.forEach(function (x) {
        var isAmt = parseAmount(x) !== null;
        var isDate = parseDateValue(x) !== null;
        if (isDate) dateN++;
        if (isAmt) numN++;
        if (RX_TYPE_VALUE.test(x)) typeN++;
        if (!isAmt && !isDate && x.length >= 2) textN++;
      });
      scores.date.push({ col: c, score: (RX.date.test(name) ? 10 : 0) + (dateN / n) * 5 });
      scores.amount.push({
        col: c,
        score: (RX.amount.test(name) ? 10 : 0) + (numN / n) * 5 - (dateN / n) * 6 - (RX_AMOUNT_EXCLUDE.test(name) ? 8 : 0)
      });
      scores.merchant.push({
        col: c,
        score: (RX.merchant.test(name) ? 10 : 0) + (textN / n) * 4 - (dateN / n) * 2 - (numN / n) * 2
      });
      scores.type.push({ col: c, score: (RX.type.test(name) ? 10 : 0) + (typeN / n) * 5 });
    }
    var used = {};
    function pick(role, min) {
      var list = scores[role].slice().sort(function (a, b) { return b.score - a.score || a.col - b.col; });
      for (var j = 0; j < list.length; j++) {
        if (!used[list[j].col] && list[j].score >= min) { used[list[j].col] = true; return list[j].col; }
      }
      return -1;
    }
    var mapping = {};
    mapping.amount = pick('amount', 4);
    mapping.date = pick('date', 3);
    mapping.merchant = pick('merchant', 2.5);
    mapping.type = pick('type', 3);
    return mapping;
  }

  /** 수동 보정 드롭다운용 열 목록 */
  function columnOptions(rows, hasHeader) {
    var width = tableWidth(rows);
    var header = (hasHeader && rows && rows[0]) ? rows[0] : [];
    var out = [];
    for (var c = 0; c < width; c++) {
      var name = collapse(header[c]);
      out.push({ index: c, letter: columnLetter(c), name: name, label: columnLetter(c) + '열' + (name ? ' · ' + name : '') });
    }
    return out;
  }

  /* ---------------- 반복 결제 묶음 ---------------- */

  function similarAmount(a, b) {
    return Math.abs(a - b) <= Math.max(SIMILAR_FLOOR, Math.max(a, b) * SIMILAR_RATE);
  }

  function cycleLabel(msList) {
    if (!msList || msList.length < 2) return '반복';
    var gaps = [];
    for (var i = 1; i < msList.length; i++) gaps.push(Math.round((msList[i] - msList[i - 1]) / 86400000));
    gaps.sort(function (a, b) { return a - b; });
    var mid = Math.floor(gaps.length / 2);
    var median = gaps.length % 2 ? gaps[mid] : (gaps[mid - 1] + gaps[mid]) / 2;
    var sum = 0;
    gaps.forEach(function (g) { sum += g; });
    var mean = Math.round(sum / gaps.length);
    if (median <= 2) return '매일';
    if (median >= 5 && median <= 9) return '주간';
    if (median >= 12 && median <= 16) return '격주';
    if (median >= 25 && median <= 35) return '월간';
    return '비정기 (평균 ' + mean + '일)';
  }

  function displayMerchant(items) {
    var counts = {};
    var best = items[0].merchant, bestN = 0;
    items.forEach(function (r) {
      var k = collapse(r.merchant);
      counts[k] = (counts[k] || 0) + 1;
      if (counts[k] > bestN) { bestN = counts[k]; best = k; }
    });
    return best;
  }

  /**
   * 같은 가맹점 + 비슷한 금액(±3% 또는 ±500원)이 다른 날 2회 이상이면 반복 결제 묶음으로 본다.
   * 각 거래 레코드의 repeat 필드에 묶음 정보를 채우고, 묶음 목록을 돌려준다.
   */
  function findRepeatedGroups(records) {
    var byMerchant = {};
    records.forEach(function (rec) {
      var key = normalizeMerchant(rec.merchant);
      if (!key) return;
      if (!byMerchant[key]) byMerchant[key] = [];
      byMerchant[key].push(rec);
    });
    var groups = [];
    Object.keys(byMerchant).forEach(function (key) {
      var items = byMerchant[key].slice().sort(function (a, b) {
        return a.amount - b.amount || (a.dateMs || 0) - (b.dateMs || 0);
      });
      var clusters = [];
      items.forEach(function (rec) {
        var placed = false;
        for (var i = 0; i < clusters.length; i++) {
          var cl = clusters[i];
          if (similarAmount(cl.sum / cl.items.length, rec.amount)) {
            cl.items.push(rec);
            cl.sum += rec.amount;
            placed = true;
            break;
          }
        }
        if (!placed) clusters.push({ items: [rec], sum: rec.amount });
      });
      clusters.forEach(function (cl) {
        if (cl.items.length < 2) return;
        var dateKeys = {};
        var msSet = {};
        var msList = [];
        cl.items.forEach(function (r) {
          var k = r.dateMs !== null ? String(r.dateMs) : (r.dateText || ('row' + r.rowIndex));
          dateKeys[k] = true;
          if (r.dateMs !== null && !msSet[r.dateMs]) { msSet[r.dateMs] = true; msList.push(r.dateMs); }
        });
        if (Object.keys(dateKeys).length < 2) return; /* 같은 날 두 번은 반복 결제로 보지 않는다 */
        msList.sort(function (a, b) { return a - b; });
        var amounts = cl.items.map(function (r) { return r.amount; });
        var avg = Math.round(cl.sum / cl.items.length);
        var g = {
          id: '',
          merchant: displayMerchant(cl.items),
          merchantKey: key,
          avgAmount: avg,
          minAmount: Math.min.apply(null, amounts),
          maxAmount: Math.max.apply(null, amounts),
          count: cl.items.length,
          cycle: cycleLabel(msList),
          total: cl.sum,
          firstDate: cl.items[0].dateIso || cl.items[0].dateText || '',
          lastDate: cl.items[cl.items.length - 1].dateIso || cl.items[cl.items.length - 1].dateText || '',
          items: cl.items
        };
        groups.push(g);
        cl.items.forEach(function (r) { r.repeat = g; });
      });
    });
    groups.sort(function (a, b) { return b.total - a.total || a.merchant.localeCompare(b.merchant); });
    groups.forEach(function (g, i) { g.id = 'rep-' + (i + 1); });
    return groups;
  }

  /* ---------------- 자동 분류 ---------------- */

  function keywordCategory(name) {
    var kw;
    if ((kw = matchKeyword(name, FOOD_KEYWORDS))) return { key: 'food', keyword: kw };
    if ((kw = matchKeyword(name, TRANSPORT_KEYWORDS))) return { key: 'transport', keyword: kw };
    if ((kw = matchKeyword(name, SHOPPING_KEYWORDS))) return { key: 'shopping', keyword: kw };
    return { key: 'other', keyword: null };
  }

  function round1(n) { return Math.round(n * 10) / 10; }

  /**
   * 명세서 표 전체를 분석한다.
   * @param {string[][]} rowsInput  원본 행(문자열)
   * @param {object} opts  { hasHeader=true, mapping={date,merchant,amount,type}, threshold=150000 }
   * @returns {object} 분석 결과
   */
  function analyze(rowsInput, opts) {
    opts = opts || {};
    var rows = (rowsInput || []).map(function (r) {
      return (r || []).map(function (v) { return str(v); });
    });
    var hasHeader = opts.hasHeader !== false;
    var threshold = Number(opts.threshold);
    if (!isFinite(threshold) || threshold < 0) threshold = DEFAULT_THRESHOLD;
    var width = tableWidth(rows);
    var mapping = opts.mapping || autoMap(rows, hasHeader);
    mapping = {
      date: Number(mapping.date), merchant: Number(mapping.merchant),
      amount: Number(mapping.amount), type: Number(mapping.type)
    };
    [['date', mapping.date], ['merchant', mapping.merchant], ['amount', mapping.amount], ['type', mapping.type]]
      .forEach(function (p) {
        if (!isFinite(p[1]) || p[1] < 0 || p[1] >= width) mapping[p[0]] = -1;
      });

    var start = hasHeader ? 1 : 0;
    var records = [];
    var canceledCount = 0, invalidAmountCount = 0, blankRowCount = 0;

    for (var i = start; i < rows.length; i++) {
      var r = rows[i] || [];
      if (isBlankRow(r)) { blankRowCount++; continue; }
      var merchant = mapping.merchant >= 0 ? collapse(r[mapping.merchant]) : '';
      var amount = mapping.amount >= 0 ? parseAmount(r[mapping.amount]) : null;
      var typeText = mapping.type >= 0 ? collapse(r[mapping.type]) : '';
      var dateText = mapping.date >= 0 ? collapse(r[mapping.date]) : '';
      var dateMs = dateText ? parseDateValue(dateText) : null;
      if (isCanceled(typeText)) { canceledCount++; continue; }
      if (amount === null || amount <= 0) { invalidAmountCount++; continue; }
      records.push({
        rowIndex: i,
        dateText: dateText,
        dateMs: dateMs,
        dateIso: dateMs !== null ? formatDate(dateMs) : dateText,
        merchant: merchant,
        amount: amount,
        typeText: typeText,
        installment: isInstallment(typeText),
        category: null,
        keyword: null,
        repeat: null
      });
    }

    var total = 0;
    records.forEach(function (rec) { total += rec.amount; });
    var count = records.length;
    var average = count ? total / count : 0;

    /* 반복 결제 묶음(고정비 포함 전체에서 찾고, 분류 우선순위에서 고정비 키워드가 먼저다) */
    var groups = findRepeatedGroups(records);

    var cats = {};
    CATEGORIES.forEach(function (c) { cats[c.key] = { key: c.key, label: c.label, desc: c.desc, amount: 0, count: 0, pct: 0 }; });

    records.forEach(function (rec) {
      var fixedKw = matchKeyword(rec.merchant, FIXED_KEYWORDS);
      if (fixedKw) {
        rec.category = 'fixed';
        rec.keyword = fixedKw;
      } else if (rec.repeat) {
        rec.category = 'repeat';
      } else if (rec.amount >= threshold || (average > 0 && rec.amount >= average * AVG_MULTIPLIER)) {
        rec.category = 'big';
        rec.keyword = rec.amount >= threshold ? '기준금액' : '평균 ' + AVG_MULTIPLIER + '배';
      } else {
        var kc = keywordCategory(rec.merchant);
        rec.category = kc.key;
        rec.keyword = kc.keyword;
      }
      rec.categoryLabel = CATEGORY_LABEL[rec.category];
      cats[rec.category].amount += rec.amount;
      cats[rec.category].count++;
    });

    CATEGORIES.forEach(function (c) {
      cats[c.key].pct = total > 0 ? round1(cats[c.key].amount / total * 100) : 0;
    });

    var categoryList = CATEGORIES.map(function (c) { return cats[c.key]; });
    var breakdown = categoryList.slice().sort(function (a, b) {
      return b.amount - a.amount || CATEGORIES.findIndex(function (c) { return c.key === a.key; }) - CATEGORIES.findIndex(function (c) { return c.key === b.key; });
    });

    var repeated = [];
    var fixedRecurringGroups = [];
    groups.forEach(function (g) {
      var isFixed = matchKeyword(g.merchant, FIXED_KEYWORDS) !== null;
      g.fixed = isFixed;
      g.category = isFixed ? 'fixed' : 'repeat';
      if (isFixed) fixedRecurringGroups.push(g); else repeated.push(g);
    });

    var fixedRecurringCount = 0;
    fixedRecurringGroups.forEach(function (g) { fixedRecurringCount += g.count; });

    var bigAmount = cats.big.amount;
    var ordinaryAmount = total - bigAmount;

    return {
      hasHeader: hasHeader,
      mapping: mapping,
      threshold: threshold,
      total: total,
      count: count,
      average: average,
      canceledCount: canceledCount,
      invalidAmountCount: invalidAmountCount,
      blankRowCount: blankRowCount,
      installmentCount: records.filter(function (rec) { return rec.installment; }).length,
      categories: categoryList,
      breakdown: breakdown,
      bigAmount: bigAmount,
      bigCount: cats.big.count,
      bigPct: total > 0 ? round1(bigAmount / total * 100) : 0,
      ordinaryAmount: ordinaryAmount,
      ordinaryCount: count - cats.big.count,
      ordinaryPct: total > 0 ? round1(ordinaryAmount / total * 100) : 0,
      fixedAmount: cats.fixed.amount,
      fixedCount: cats.fixed.count,
      fixedPct: cats.fixed.pct,
      repeatAmount: cats.repeat.amount,
      repeatCount: cats.repeat.count,
      repeatPct: cats.repeat.pct,
      repeated: repeated,
      fixedRecurringGroups: fixedRecurringGroups,
      fixedRecurringCount: fixedRecurringCount,
      records: records
    };
  }

  /* ---------------- 정리된 CSV 행 ---------------- */

  var CSV_HEADER = ['이용일자', '가맹점', '이용금액', '자동분류', '반복결제', '할부/구분'];

  function toResultRows(analysis) {
    var rows = [CSV_HEADER.slice()];
    if (!analysis) return rows;
    analysis.records.forEach(function (rec) {
      rows.push([
        rec.dateIso || rec.dateText || '',
        rec.merchant || '',
        String(rec.amount),
        CATEGORY_LABEL[rec.category] || rec.category || '',
        rec.repeat ? (rec.repeat.cycle + ' ' + rec.repeat.count + '회') : '',
        rec.typeText || ''
      ]);
    });
    return rows;
  }

  /* ---------------- 내장 샘플 명세서 ---------------- */

  var SAMPLE_NAME = '샘플 카드 명세서 (2026년 11~12월)';
  var SAMPLE_HEADER = '이용일자,이용가맹점,이용금액,할부/구분';
  var SAMPLE_LINES = [
    /* 고정비 10건 */
    '2026-11-01,SKT 통신요금,69000,일시불',
    '2026-12-01,SKT 통신요금,69000,일시불',
    '2026-11-05,아파트관리비,215000,일시불',
    '2026-12-05,아파트관리비,215000,일시불',
    '2026-11-10,넷플릭스,17000,일시불',
    '2026-12-10,넷플릭스,17000,일시불',
    '2026-11-15,삼성화재 실손보험,85400,일시불',
    '2026-12-15,삼성화재 실손보험,85400,일시불',
    '2026-11-20,KT 인터넷,38500,일시불',
    '2026-12-20,한국전력 전기요금,47200,일시불',
    /* 반복 결제·구독 의심 7건 (애플 스토어 월간 · 스타벅스 격주 · 쿠팡 멤버십 월간) */
    '2026-11-03,애플 스토어,11000,일시불',
    '2026-12-03,애플 스토어,11000,일시불',
    '2026-11-07,스타벅스,4500,일시불',
    '2026-11-21,스타벅스,4500,일시불',
    '2026-12-05,스타벅스,4500,일시불',
    '2026-11-25,쿠팡 멤버십,7890,일시불',
    '2026-12-25,쿠팡 멤버십,7890,일시불',
    /* 일회성 큰 지출 3건 */
    '2026-11-09,하이마트,1290000,할부 3개월',
    '2026-12-11,서울아산병원,480000,일시불',
    '2026-12-19,대한항공,420000,일시불',
    /* 식비/카페/편의점 11건 */
    '2026-11-04,배달의민족,32000,일시불',
    '2026-11-08,김밥천국,9500,일시불',
    '2026-11-13,GS25,8200,일시불',
    '2026-11-19,교촌치킨,23000,일시불',
    '2026-11-26,투썸플레이스,6300,일시불',
    '2026-12-02,배달의민족,28500,일시불',
    '2026-12-07,CU,6800,일시불',
    '2026-12-13,맥도날드,11900,일시불',
    '2026-12-18,한솥도시락,7500,일시불',
    '2026-12-22,이마트24,4200,일시불',
    '2026-12-24,빽다방,3500,일시불',
    /* 교통/주유 7건 */
    '2026-11-06,GS칼텍스,72000,일시불',
    '2026-11-14,코레일 KTX,38000,일시불',
    '2026-11-22,GS칼텍스,58000,일시불',
    '2026-12-06,GS칼텍스,64000,일시불',
    '2026-12-09,카카오T 택시,14500,일시불',
    '2026-12-16,티머니,30000,일시불',
    '2026-12-21,하이패스,6800,일시불',
    /* 쇼핑/의류 5건 */
    '2026-11-11,무신사,89000,일시불',
    '2026-11-17,올리브영,34500,일시불',
    '2026-12-04,다이소,12000,일시불',
    '2026-12-14,네이버쇼핑,56700,일시불',
    '2026-12-23,유니클로,49900,일시불',
    /* 기타 3건 */
    '2026-11-16,미용실,30000,일시불',
    '2026-12-08,동물병원,62000,일시불',
    '2026-12-17,필라테스,90000,일시불',
    /* 취소 1건 — 집계에서 제외 */
    '2026-12-10,쿠팡,54000,취소'
  ];
  var SAMPLE_CSV = SAMPLE_HEADER + '\n' + SAMPLE_LINES.join('\n') + '\n';

  var api = {
    DEFAULT_THRESHOLD: DEFAULT_THRESHOLD,
    AVG_MULTIPLIER: AVG_MULTIPLIER,
    SIMILAR_RATE: SIMILAR_RATE,
    SIMILAR_FLOOR: SIMILAR_FLOOR,
    MAX_FILE_BYTES: MAX_FILE_BYTES,
    MAX_ROWS: MAX_ROWS,
    PREVIEW_ROWS: PREVIEW_ROWS,
    CATEGORIES: CATEGORIES,
    CATEGORY_LABEL: CATEGORY_LABEL,
    CSV_HEADER: CSV_HEADER,
    FIXED_KEYWORDS: FIXED_KEYWORDS,
    FOOD_KEYWORDS: FOOD_KEYWORDS,
    TRANSPORT_KEYWORDS: TRANSPORT_KEYWORDS,
    SHOPPING_KEYWORDS: SHOPPING_KEYWORDS,
    SAMPLE_NAME: SAMPLE_NAME,
    SAMPLE_CSV: SAMPLE_CSV,
    collapse: collapse,
    normalizeMerchant: normalizeMerchant,
    hasKeyword: hasKeyword,
    matchKeyword: matchKeyword,
    parseAmount: parseAmount,
    parseDateValue: parseDateValue,
    formatDate: formatDate,
    isCanceled: isCanceled,
    isInstallment: isInstallment,
    columnLetter: columnLetter,
    tableWidth: tableWidth,
    isBlankRow: isBlankRow,
    detectHeaderRow: detectHeaderRow,
    autoMap: autoMap,
    columnOptions: columnOptions,
    similarAmount: similarAmount,
    cycleLabel: cycleLabel,
    findRepeatedGroups: findRepeatedGroups,
    keywordCategory: keywordCategory,
    analyze: analyze,
    toResultRows: toResultRows
  };

  root.CardCore = api;
})(typeof window !== 'undefined' ? window : this);
