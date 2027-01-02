/* modudot 카드 명세서 소비 해부기 — 화면 동작
 * 파일 읽기(CSV·TSV·XLSX, EUC-KR/CP949 자동 감지) → 열 자동 매핑/수동 보정 → 자동 분류 → 차트·반복 결제 목록·CSV 저장.
 * 모든 처리는 이 브라우저 안에서만 한다. 네트워크 요청·저장소·전송 API를 쓰지 않는다.
 */
(function () {
  'use strict';

  var C = window.CardCore;
  var S = window.SheetCore;
  var XLSX = window.XLSX;

  var ACCEPT_EXT = ['csv', 'tsv', 'xlsx', 'xls'];

  var el = {};
  var state = {
    rows: null,
    hasHeader: true,
    mapping: { date: -1, merchant: -1, amount: -1, type: -1 },
    threshold: C.DEFAULT_THRESHOLD,
    sourceName: '',
    sourceKind: '',          /* 'file' | 'sample' */
    bytes: null,             /* 텍스트 파일 원본 바이트(인코딩 다시 읽기용) */
    ext: '',
    encoding: 'auto',
    meta: { format: '', encoding: '', size: 0, sheets: '', rowCount: 0 },
    analysis: null
  };

  function $(id) { return document.getElementById(id); }
  function setDataset(key, value) { document.documentElement.dataset[key] = String(value); }

  function clearChildren(node) {
    while (node && node.firstChild) node.removeChild(node.firstChild);
  }

  function fmtWon(n) {
    var v = Math.round(Number(n) || 0);
    return v.toLocaleString('ko-KR') + '원';
  }
  function fmtNum(n) {
    return Math.round(Number(n) || 0).toLocaleString('ko-KR');
  }
  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function dateCellToString(v) {
    if (v instanceof Date && !isNaN(v.getTime())) {
      return v.getFullYear() + '-' + pad2(v.getMonth() + 1) + '-' + pad2(v.getDate());
    }
    if (typeof v === 'number' && isFinite(v)) return String(v);
    return v == null ? '' : String(v);
  }

  /* ---------------- 상태 표시 ---------------- */

  function showAlert(messages) {
    var list = Array.isArray(messages) ? messages : [messages];
    clearChildren(el.fileAlert);
    list.forEach(function (msg) {
      var p = document.createElement('p');
      p.textContent = msg;
      el.fileAlert.appendChild(p);
    });
    el.fileAlert.hidden = false;
  }

  function clearAlert() {
    el.fileAlert.hidden = true;
    clearChildren(el.fileAlert);
  }

  function setStatus(text, isError) {
    el.actionStatus.textContent = text || '';
    el.actionStatus.classList.toggle('is-error', !!isError);
    el.actionStatus.hidden = !text;
  }

  /* ---------------- 열 매핑 드롭다운 ---------------- */

  function rebuildMappingSelects() {
    var opts = state.rows ? C.columnOptions(state.rows, state.hasHeader) : [];
    var roles = [
      { id: 'map-date', key: 'date', optional: false },
      { id: 'map-merchant', key: 'merchant', optional: false },
      { id: 'map-amount', key: 'amount', optional: false },
      { id: 'map-type', key: 'type', optional: true }
    ];
    roles.forEach(function (role) {
      var sel = el[role.key + 'Select'];
      if (!sel) return;
      clearChildren(sel);
      if (!state.rows) {
        var ph0 = document.createElement('option');
        ph0.value = '-1';
        ph0.textContent = '파일을 먼저 불러와 주세요';
        sel.appendChild(ph0);
        sel.disabled = true;
        return;
      }
      if (role.optional) {
        var none = document.createElement('option');
        none.value = '-1';
        none.textContent = '사용 안 함';
        sel.appendChild(none);
      }
      opts.forEach(function (o) {
        var opt = document.createElement('option');
        opt.value = String(o.index);
        opt.textContent = o.label;
        sel.appendChild(opt);
      });
      sel.disabled = false;
      sel.value = String(state.mapping[role.key] >= 0 ? state.mapping[role.key] : -1);
      if (sel.value === '' || sel.value === null) sel.value = '-1';
    });
  }

  /* ---------------- 분석·렌더 ---------------- */

  function analyzeAndRender() {
    if (!state.rows) return;
    var before = Number(document.documentElement.dataset.analyzeCount || '0');
    state.analysis = C.analyze(state.rows, {
      hasHeader: state.hasHeader,
      mapping: state.mapping,
      threshold: state.threshold
    });
    render();
    setDataset('analyzeCount', before + 1);
  }

  function render() {
    var a = state.analysis;
    if (!a) { renderEmpty(); return; }

    /* 파일 정보 배지 */
    el.fileName.textContent = state.sourceName || '명세서';
    el.fileSize.textContent = state.meta.size ? S.formatBytes(state.meta.size) : (state.sourceKind === 'sample' ? '내장 샘플' : '');
    el.fileSize.hidden = !el.fileSize.textContent;
    el.fileFormat.textContent = state.meta.format || 'CSV';
    el.fileEncoding.textContent = state.meta.encoding || 'UTF-8';
    el.fileRows.textContent = '분석 ' + fmtNum(a.count) + '건' + (a.canceledCount ? ' · 취소 ' + fmtNum(a.canceledCount) + '건 제외' : '');
    el.fileInfo.hidden = false;
    el.fileEncodingHint.hidden = !state.meta.mojibakeHint;
    if (state.meta.mojibakeHint) {
      el.fileEncodingHint.textContent = state.meta.mojibakeHint;
    }

    if (!a.count) {
      renderEmpty();
      el.resultSummary.textContent = '명세서에서 집계할 결제 거래를 찾지 못했습니다. 열 매핑과 금액 열을 확인해 주세요.';
      el.downloadBtn.disabled = true;
      el.resetBtn.disabled = false;
      return;
    }

    el.resultEmpty.hidden = true;
    el.resultArea.hidden = false;

    /* 요약 문장 */
    el.resultSummary.textContent = '총 ' + fmtNum(a.count) + '건 · ' + fmtWon(a.total) + ' · 평균 ' + fmtWon(a.average) +
      '. 큰 지출 ' + fmtNum(a.bigCount) + '건(' + fmtWon(a.bigAmount) + ')을 빼면 평소 소비는 ' +
      fmtWon(a.ordinaryAmount) + '(' + a.ordinaryPct + '%)입니다.';

    /* 통계 카드 */
    el.statTotal.textContent = fmtWon(a.total);
    el.statTotalSub.textContent = '결제 ' + fmtNum(a.count) + '건' + (a.canceledCount ? ' · 취소 ' + a.canceledCount + '건 제외' : '');
    el.statOrdinary.textContent = fmtWon(a.ordinaryAmount);
    el.statOrdinarySub.textContent = fmtNum(a.ordinaryCount) + '건 · ' + a.ordinaryPct + '%';
    el.statBig.textContent = fmtWon(a.bigAmount);
    el.statBigSub.textContent = fmtNum(a.bigCount) + '건 · ' + a.bigPct + '%';
    el.statFixed.textContent = fmtWon(a.fixedAmount);
    el.statFixedSub.textContent = fmtNum(a.fixedCount) + '건 · ' + a.fixedPct + '%';
    el.statRepeat.textContent = fmtWon(a.repeatAmount);
    el.statRepeatSub.textContent = fmtNum(a.repeatCount) + '건 · ' + a.repeatPct + '%';
    el.statAverage.textContent = fmtWon(a.average);
    el.statAverageSub.textContent = '평균의 ' + C.AVG_MULTIPLIER + '배 = ' + fmtWon(Math.round(a.average * C.AVG_MULTIPLIER));

    el.thresholdHint.textContent = '기준 ' + fmtWon(a.threshold) + ' 이상이거나 평균 결제 금액의 ' + C.AVG_MULTIPLIER +
      '배(' + fmtWon(Math.round(a.average * C.AVG_MULTIPLIER)) + ') 이상이면 ‘일회성 큰 지출’로 분리합니다.';

    renderChart(a);
    renderRepeat(a);
    renderTable(a);

    el.downloadBtn.disabled = false;
    el.resetBtn.disabled = false;
  }

  function zeroStats() {
    el.statTotal.textContent = '0원';
    el.statTotalSub.textContent = '결제 0건';
    el.statOrdinary.textContent = '0원';
    el.statOrdinarySub.textContent = '0건 · 0%';
    el.statBig.textContent = '0원';
    el.statBigSub.textContent = '0건 · 0%';
    el.statFixed.textContent = '0원';
    el.statFixedSub.textContent = '0건 · 0%';
    el.statRepeat.textContent = '0원';
    el.statRepeatSub.textContent = '0건 · 0%';
    el.statAverage.textContent = '0원';
    el.statAverageSub.textContent = '평균의 ' + C.AVG_MULTIPLIER + '배 = 0원';
  }

  function renderEmpty() {
    el.resultEmpty.hidden = false;
    el.resultArea.hidden = true;
    clearChildren(el.chart);
    clearChildren(el.repeatList);
    clearChildren(el.txTbody);
    el.repeatNote.hidden = true;
    el.chartCaption.textContent = '';
    el.txCaption.textContent = '';
    zeroStats();
    if (!state.rows) {
      el.resultSummary.textContent = '아직 분석한 카드 명세서가 없습니다.';
      el.fileInfo.hidden = true;
    }
    el.downloadBtn.disabled = true;
  }

  function renderChart(a) {
    clearChildren(el.chart);
    var items = a.breakdown.filter(function (c) { return c.amount > 0; });
    items.forEach(function (cat) {
      var row = document.createElement('div');
      row.className = 'ca-bar-row';
      row.setAttribute('data-cat', cat.key);

      var top = document.createElement('div');
      top.className = 'ca-bar-top';
      var label = document.createElement('span');
      label.className = 'ca-bar-label';
      label.textContent = cat.label;
      var value = document.createElement('span');
      value.className = 'ca-bar-value';
      value.textContent = fmtWon(cat.amount) + ' · ' + cat.pct + '% · ' + fmtNum(cat.count) + '건';
      top.appendChild(label);
      top.appendChild(value);

      var track = document.createElement('div');
      track.className = 'ca-bar-track';
      var fill = document.createElement('div');
      fill.className = 'ca-bar-fill c-' + cat.key;
      fill.style.width = Math.max(cat.pct, 1.2) + '%';
      track.appendChild(fill);

      row.appendChild(top);
      row.appendChild(track);
      el.chart.appendChild(row);
    });
    el.chart.setAttribute('aria-label', '카테고리 비중: ' +
      items.map(function (c) { return c.label + ' ' + c.pct + '%'; }).join(', '));
    el.chartCaption.textContent = items.length
      ? '총액 ' + fmtWon(a.total) + ' 대비 비중입니다. 가장 큰 항목은 ' + items[0].label + '(' + items[0].pct + '%)입니다.'
      : '';
  }

  function renderRepeat(a) {
    clearChildren(el.repeatList);
    var groups = a.repeated || [];
    el.repeatEmpty.hidden = groups.length > 0;
    el.repeatListWrap.hidden = groups.length === 0;
    groups.forEach(function (g) {
      var li = document.createElement('li');
      li.className = 'ca-repeat-item';

      var main = document.createElement('div');
      main.className = 'ca-repeat-main';
      var name = document.createElement('strong');
      name.textContent = g.merchant;
      var badge = document.createElement('span');
      badge.className = 'badge info ca-repeat-badge';
      badge.textContent = g.cycle + ' · ' + g.count + '회';
      main.appendChild(name);
      main.appendChild(badge);

      var meta = document.createElement('div');
      meta.className = 'ca-repeat-meta';
      var amountText = g.minAmount === g.maxAmount
        ? fmtWon(g.avgAmount) + ' × ' + g.count + '회'
        : fmtWon(g.minAmount) + '~' + fmtWon(g.maxAmount) + ' × ' + g.count + '회';
      var s1 = document.createElement('span');
      s1.textContent = amountText;
      var s2 = document.createElement('span');
      s2.className = 'ca-repeat-total';
      s2.textContent = '합계 ' + fmtWon(g.total);
      meta.appendChild(s1);
      meta.appendChild(s2);

      li.appendChild(main);
      li.appendChild(meta);
      el.repeatList.appendChild(li);
    });

    if (a.fixedRecurringCount > 0) {
      var names = (a.fixedRecurringGroups || []).map(function (g) { return g.merchant; });
      var shown = names.slice(0, 4).join(' · ') + (names.length > 4 ? ' 외 ' + (names.length - 4) + '곳' : '');
      el.repeatNote.textContent = '고정비로 분류된 정기 결제 ' + a.fixedRecurringCount + '건(' + shown + ')은 고정비에 포함되어 이 목록에서 빠집니다.';
      el.repeatNote.hidden = false;
    } else {
      el.repeatNote.hidden = true;
    }
  }

  function renderTable(a) {
    clearChildren(el.txTbody);
    var rows = a.records.slice(0, C.PREVIEW_ROWS);
    rows.forEach(function (rec) {
      var tr = document.createElement('tr');
      var cells = [];

      var tdDate = document.createElement('td');
      tdDate.textContent = rec.dateIso || rec.dateText || '-';
      cells.push(tdDate);

      var tdMerchant = document.createElement('td');
      tdMerchant.textContent = rec.merchant || '-';
      tdMerchant.className = 'ca-td-merchant';
      cells.push(tdMerchant);

      var tdAmount = document.createElement('td');
      tdAmount.textContent = fmtNum(rec.amount);
      tdAmount.className = 'is-num';
      cells.push(tdAmount);

      var tdCat = document.createElement('td');
      var badge = document.createElement('span');
      badge.className = 'badge cat-' + rec.category;
      badge.textContent = rec.categoryLabel;
      tdCat.appendChild(badge);
      cells.push(tdCat);

      var tdRepeat = document.createElement('td');
      tdRepeat.textContent = rec.repeat ? (rec.repeat.cycle + ' ' + rec.repeat.count + '회') : '-';
      cells.push(tdRepeat);

      var tdType = document.createElement('td');
      tdType.textContent = rec.typeText || '-';
      cells.push(tdType);

      cells.forEach(function (td) { tr.appendChild(td); });
      el.txTbody.appendChild(tr);
    });

    var caption = '전체 ' + fmtNum(a.count) + '건' + (a.count > C.PREVIEW_ROWS ? ' 중 앞 ' + C.PREVIEW_ROWS + '건만 표시' : ' 모두 표시') +
      ' · 전체 내역은 CSV로 내려받습니다.';
    if (a.canceledCount) caption += ' 취소·환불 ' + fmtNum(a.canceledCount) + '건은 집계에서 제외했습니다.';
    if (a.invalidAmountCount) caption += ' 금액을 읽지 못한 행 ' + fmtNum(a.invalidAmountCount) + '건은 제외했습니다.';
    if (a.installmentCount) caption += ' 할부 거래 ' + fmtNum(a.installmentCount) + '건은 이번 명세서 청구액 기준으로 집계했습니다.';
    el.txCaption.textContent = caption;
  }

  /* ---------------- 파일 불러오기 ---------------- */

  function resetSource() {
    state.rows = null;
    state.bytes = null;
    state.ext = '';
    state.sourceName = '';
    state.sourceKind = '';
    state.analysis = null;
    state.mapping = { date: -1, merchant: -1, amount: -1, type: -1 };
    state.meta = { format: '', encoding: '', size: 0, sheets: '', rowCount: 0, mojibakeHint: '' };
  }

  function setRows(rows, meta) {
    var normalized = rows.map(function (r) {
      return (r || []).map(function (v) { return v == null ? '' : String(v); });
    });
    /* 완전히 빈 꼬리 행은 버린다 */
    while (normalized.length && C.isBlankRow(normalized[normalized.length - 1])) normalized.pop();
    if (!normalized.length) throw new Error('EMPTY_SHEET');
    if (normalized.length > C.MAX_ROWS + 1) throw new Error('TOO_MANY_ROWS');

    state.rows = normalized;
    state.hasHeader = C.detectHeaderRow(normalized);
    el.optHeader.checked = state.hasHeader;
    state.mapping = C.autoMap(normalized, state.hasHeader);
    state.meta = Object.assign({ format: 'CSV', encoding: 'UTF-8', size: 0, sheets: '', mojibakeHint: '' }, meta || {});
    rebuildMappingSelects();
    clearAlert();
    analyzeAndRender();

    if (state.mapping.amount < 0) {
      showAlert('금액 열을 자동으로 찾지 못했습니다. 왼쪽 설정에서 ‘금액’ 열을 직접 골라 주세요.');
    } else if (state.mapping.merchant < 0 || state.mapping.date < 0) {
      showAlert('열을 일부 자동으로 찾지 못했습니다. 왼쪽 설정에서 날짜·가맹점 열을 확인해 주세요.');
    }
  }

  function loadTextBuffer(buf, name, size, ext) {
    var bytes = new Uint8Array(buf);
    var decoded = S.decodeBytes(bytes, state.encoding);
    var text = decoded.text;
    var delimiter = ext === 'tsv' ? '\t' : S.detectDelimiter(text);
    var rows = S.parseDelimited(text, delimiter);
    if (!rows.length) throw new Error('EMPTY_SHEET');
    if (rows.length > C.MAX_ROWS + 1) throw new Error('TOO_MANY_ROWS');
    var fmt = delimiter === '\t' ? 'TSV' : delimiter === ',' ? 'CSV' : 'CSV (' + delimiter + ')';
    var encLabel = S.encodingLabel(decoded.encoding) + ' · ' + (state.encoding === 'auto' ? '자동 감지' : '직접 선택') + (decoded.bom ? ' · BOM' : '');
    var hint = '';
    if (state.encoding === 'auto' && decoded.encoding === 'utf-8' && S.looksLikeMojibake(text)) {
      hint = '글자가 깨져 보이면 왼쪽 설정의 ‘CSV 인코딩’을 EUC-KR(CP949)로 직접 골라 보세요.';
    }
    state.sourceName = name;
    state.sourceKind = 'file';
    state.bytes = bytes;
    state.ext = ext;
    el.encodingSelect.disabled = false;
    setRows(rows, { format: fmt, encoding: encLabel, size: size, mojibakeHint: hint });
  }

  function loadXlsxBuffer(buf, name, size, ext) {
    if (!XLSX || typeof XLSX.read !== 'function') throw new Error('NO_XLSX');
    var bytes = new Uint8Array(buf);
    /* 엑셀 컨테이너 서명 확인 — 손상된 파일이 텍스트 표로 잘못 읽히지 않게 한다 */
    var isZip = bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4B;
    var isOle = bytes.length > 8 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
    if (ext === 'xlsx' ? !isZip : !(isOle || isZip)) throw new Error('BAD_XLSX');
    var wb;
    try {
      wb = XLSX.read(bytes, { type: 'array', cellDates: true });
    } catch (e) {
      throw new Error('BAD_XLSX');
    }
    if (!wb || !wb.SheetNames || !wb.SheetNames.length) throw new Error('BAD_XLSX');
    var ws = wb.Sheets[wb.SheetNames[0]];
    var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    var rows = aoa.map(function (r) { return (r || []).map(dateCellToString); });
    if (rows.length > C.MAX_ROWS + 1) throw new Error('TOO_MANY_ROWS');
    state.sourceName = name;
    state.sourceKind = 'file';
    state.bytes = null;
    state.ext = 'xlsx';
    el.encodingSelect.disabled = true;
    var sheets = wb.SheetNames.length > 1 ? '시트 ' + wb.SheetNames.length + '개 중 첫 시트' : '';
    setRows(rows, { format: 'XLSX', encoding: '엑셀 내부 형식', size: size, sheets: sheets });
  }

  function loadBuffer(buf, name, size, ext) {
    setDataset('cardBusy', 'true');
    try {
      if (ext === 'xlsx' || ext === 'xls') {
        loadXlsxBuffer(buf, name, size, ext);
      } else {
        loadTextBuffer(buf, name, size, ext);
      }
    } catch (e) {
      var msg = '명세서를 읽지 못했습니다. 파일 형식을 확인해 주세요.';
      if (e && e.message === 'EMPTY_SHEET') msg = '명세서에서 표 데이터를 찾지 못했습니다. 빈 파일인지 확인해 주세요.';
      else if (e && e.message === 'TOO_MANY_ROWS') msg = '한 번에 분석할 수 있는 행 수(' + fmtNum(C.MAX_ROWS) + '행)를 넘었습니다. 명세서를 나눠 올려 주세요.';
      else if (e && e.message === 'BAD_XLSX') msg = '엑셀 파일을 읽지 못했습니다. 파일이 손상되었거나 엑셀 통합 문서(.xlsx)가 아닌지 확인해 주세요.';
      else if (e && e.message === 'NO_XLSX') msg = '엑셀을 읽는 라이브러리를 불러오지 못했습니다. 페이지를 새로고침해 주세요.';
      showAlert(msg);
    } finally {
      setDataset('cardBusy', 'false');
    }
  }

  function handleFiles(fileList) {
    if (!fileList || !fileList.length) return;
    var file = fileList[0];
    var ext = S.getExtension(file.name);
    if (ACCEPT_EXT.indexOf(ext) === -1) {
      showAlert('지원하지 않는 파일 형식입니다. 카드사 명세서의 .csv · .tsv · .xlsx 파일을 올려 주세요.');
      return;
    }
    if (!file.size) {
      showAlert('빈 파일입니다. 내용이 들어 있는 명세서 파일을 올려 주세요.');
      return;
    }
    if (file.size > C.MAX_FILE_BYTES) {
      showAlert('파일이 너무 큽니다. ' + S.formatBytes(C.MAX_FILE_BYTES) + ' 이하의 명세서 파일을 올려 주세요.');
      return;
    }
    clearAlert();
    setDataset('cardBusy', 'true');
    var reader = new FileReader();
    reader.onerror = function () {
      setDataset('cardBusy', 'false');
      showAlert('파일을 읽지 못했습니다. 다시 시도해 주세요.');
    };
    reader.onload = function () {
      loadBuffer(reader.result, file.name, file.size, ext);
      setDataset('cardBusy', 'false');
    };
    reader.readAsArrayBuffer(file);
  }

  function loadSample() {
    clearAlert();
    setDataset('cardBusy', 'true');
    try {
      var rows = S.parseDelimited(C.SAMPLE_CSV, ',');
      state.sourceName = C.SAMPLE_NAME;
      state.sourceKind = 'sample';
      state.bytes = null;
      state.ext = '';
      state.encoding = 'auto';
      el.encodingSelect.value = 'auto';
      el.encodingSelect.disabled = true;
      state.threshold = C.DEFAULT_THRESHOLD;
      el.threshold.value = String(C.DEFAULT_THRESHOLD);
      setRows(rows, { format: '샘플 데이터', encoding: 'UTF-8', size: 0, mojibakeHint: '' });
      setStatus('샘플 명세서 48행을 불러왔습니다. 내 명세서 파일을 올리면 같은 방식으로 분석합니다.', false);
    } catch (e) {
      showAlert('샘플 데이터를 불러오지 못했습니다.');
    } finally {
      setDataset('cardBusy', 'false');
    }
  }

  /* ---------------- 다운로드 · 초기화 ---------------- */

  function onDownload() {
    var a = state.analysis;
    if (!a || !a.count) return;
    var rows = C.toResultRows(a);
    var csv = S.toCSV(rows, ',');
    var base = state.sourceKind === 'sample' ? '카드명세서-샘플' : (S.baseName(state.sourceName) || '카드명세서');
    var filename = S.sanitizeFileName(base + '-card-analysis.csv', 'card-analysis.csv');
    var bytes = new TextEncoder().encode(csv);
    var blob = new Blob([new Uint8Array([0xEF, 0xBB, 0xBF]), bytes], { type: 'text/csv;charset=utf-8' });
    var url = URL.createObjectURL(blob);
    var link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
    var n = Number(document.documentElement.dataset.downloadCount || '0') + 1;
    setDataset('downloadCount', n);
    setStatus(filename + ' 다운로드 완료 · ' + fmtNum(a.count) + '건 · UTF-8 BOM(엑셀 한글 호환)', false);
  }

  function resetAll() {
    resetSource();
    state.threshold = C.DEFAULT_THRESHOLD;
    state.hasHeader = true;
    state.encoding = 'auto';
    el.threshold.value = String(C.DEFAULT_THRESHOLD);
    el.encodingSelect.value = 'auto';
    el.encodingSelect.disabled = true;
    el.optHeader.checked = true;
    el.fileInput.value = '';
    clearAlert();
    setStatus('', false);
    rebuildMappingSelects();
    renderEmpty();
    el.thresholdHint.textContent = '기준 ' + fmtWon(state.threshold) + ' 이상이거나 평균 결제 금액의 ' + C.AVG_MULTIPLIER + '배 이상이면 ‘일회성 큰 지출’로 분리합니다.';
    el.resetBtn.disabled = true;
    el.chartCaption.textContent = '';
    el.repeatEmpty.hidden = false;
    el.repeatListWrap.hidden = true;
    el.txCaption.textContent = '';
  }

  /* ---------------- 이벤트 연결 ---------------- */

  function bindEvents() {
    el.dropzone.addEventListener('click', function (e) {
      if (e.target === el.fileInput) return;
      if (e.target.closest && e.target.closest('button, a')) return;
      el.fileInput.click();
    });
    el.dropzone.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); el.fileInput.click(); }
    });
    el.pickBtn.addEventListener('click', function (e) {
      e.preventDefault();
      e.stopPropagation();
      el.fileInput.click();
    });
    el.fileInput.addEventListener('change', function () {
      handleFiles(el.fileInput.files);
    });
    ['dragenter', 'dragover'].forEach(function (evt) {
      el.dropzone.addEventListener(evt, function (e) {
        e.preventDefault();
        e.stopPropagation();
        el.dropzone.classList.add('is-dragover');
      });
    });
    ['dragleave', 'dragend'].forEach(function (evt) {
      el.dropzone.addEventListener(evt, function (e) {
        e.preventDefault();
        e.stopPropagation();
        el.dropzone.classList.remove('is-dragover');
      });
    });
    el.dropzone.addEventListener('drop', function (e) {
      e.preventDefault();
      e.stopPropagation();
      el.dropzone.classList.remove('is-dragover');
      if (e.dataTransfer && e.dataTransfer.files) handleFiles(e.dataTransfer.files);
    });
    el.sampleBtn.addEventListener('click', loadSample);

    el.encodingSelect.addEventListener('change', function () {
      state.encoding = el.encodingSelect.value;
      if (state.sourceKind === 'file' && state.bytes && state.ext !== 'xlsx' && state.ext !== 'xls') {
        setDataset('cardBusy', 'true');
        try {
          loadTextBuffer(state.bytes.buffer.slice(state.bytes.byteOffset, state.bytes.byteOffset + state.bytes.byteLength), state.sourceName, state.meta.size, state.ext);
        } catch (e) {
          showAlert('선택한 인코딩으로는 명세서를 읽지 못했습니다. 다른 인코딩을 골라 보세요.');
        } finally {
          setDataset('cardBusy', 'false');
        }
      }
    });

    el.optHeader.addEventListener('change', function () {
      if (!state.rows) return;
      state.hasHeader = el.optHeader.checked;
      state.mapping = C.autoMap(state.rows, state.hasHeader);
      rebuildMappingSelects();
      analyzeAndRender();
    });

    [['date', el.dateSelect], ['merchant', el.merchantSelect], ['amount', el.amountSelect], ['type', el.typeSelect]].forEach(function (pair) {
      var key = pair[0], sel = pair[1];
      sel.addEventListener('change', function () {
        if (!state.rows) return;
        state.mapping[key] = Number(sel.value);
        analyzeAndRender();
      });
    });

    el.threshold.addEventListener('input', function () {
      var v = Number(el.threshold.value);
      if (!isFinite(v) || v < 10000) return;
      state.threshold = Math.min(Math.max(Math.round(v), 10000), 10000000);
      if (state.rows) analyzeAndRender();
    });
    el.threshold.addEventListener('change', function () {
      var v = Number(el.threshold.value);
      if (!isFinite(v) || v < 10000) { el.threshold.value = String(state.threshold); return; }
      el.threshold.value = String(state.threshold);
    });

    el.downloadBtn.addEventListener('click', onDownload);
    el.resetBtn.addEventListener('click', resetAll);
  }

  function init() {
    el = {
      dropzone: $('dropzone'), pickBtn: $('pick-btn'), fileInput: $('file-input'), sampleBtn: $('sample-btn'),
      fileAlert: $('file-alert'), fileInfo: $('file-info'), fileName: $('file-name'), fileSize: $('file-size'),
      fileFormat: $('file-format'), fileEncoding: $('file-encoding'), fileRows: $('file-rows'),
      fileEncodingHint: $('encoding-hint'),
      encodingSelect: $('encoding-select'), optHeader: $('opt-header'),
      dateSelect: $('map-date'), merchantSelect: $('map-merchant'), amountSelect: $('map-amount'), typeSelect: $('map-type'),
      threshold: $('threshold'), thresholdHint: $('threshold-hint'),
      resultSummary: $('result-summary'), resultEmpty: $('result-empty'), resultArea: $('result-area'),
      statTotal: $('stat-total'), statTotalSub: $('stat-total-sub'),
      statOrdinary: $('stat-ordinary'), statOrdinarySub: $('stat-ordinary-sub'),
      statBig: $('stat-big'), statBigSub: $('stat-big-sub'),
      statFixed: $('stat-fixed'), statFixedSub: $('stat-fixed-sub'),
      statRepeat: $('stat-repeat'), statRepeatSub: $('stat-repeat-sub'),
      statAverage: $('stat-average'), statAverageSub: $('stat-average-sub'),
      chart: $('cat-chart'), chartCaption: $('chart-caption'),
      repeatList: $('repeat-list'), repeatListWrap: $('repeat-list-wrap'), repeatEmpty: $('repeat-empty'), repeatNote: $('repeat-note'),
      txTable: $('tx-table'), txTbody: $('tx-tbody'), txCaption: $('tx-caption'),
      downloadBtn: $('download-btn'), resetBtn: $('reset-btn'), actionStatus: $('action-status')
    };
    if (!C || !S) return;
    bindEvents();
    rebuildMappingSelects();
    resetAll();
    el.resetBtn.disabled = true;
    setDataset('cardReady', 'true');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
