/* modudot 엑셀·CSV 변환기 — 화면 동작
 * 모든 처리는 이 브라우저 안에서만 실행된다(서버 전송·브라우저 저장소 사용 없음).
 * 표 미리보기는 createElement + textContent만 사용한다(HTML 주입 API 미사용).
 */
(function () {
  'use strict';

  var Core = window.SheetCore;
  var Euckr = window.SheetEuckr;
  var XLSX = window.XLSX;

  var MAX_FILE_BYTES = Core.MAX_FILE_BYTES;
  var ALLOWED_EXT = { xlsx: true, xls: true, csv: true, tsv: true, json: true };
  var FORMAT_LABEL = {
    xlsx: 'XLSX (엑셀)',
    csv: 'CSV (UTF-8)',
    'csv-euckr': 'CSV (EUC-KR)',
    tsv: 'TSV',
    json: 'JSON'
  };

  function $(id) { return document.getElementById(id); }

  var el = {};
  var state = {
    sourceName: '',
    sourceSize: 0,
    sourceKind: '',       /* 'file' | 'paste' */
    fileExt: '',
    fileBytes: null,      /* csv/tsv/json 파일의 원본 바이트 — 인코딩 변경 시 재디코딩 */
    workbook: null,
    sheetNames: [],
    sheetIndex: 0,
    encodingUsed: '',
    encodingBom: false,
    encodingSuspicious: false, /* 자동 감지 UTF-8 에서 모지바케(CP949 오탐) 의심 글자가 보일 때 */
    rawRows: [],
    columns: [],
    excludedCols: {},
    result: null,
    lastLoadCount: 0,
    renderCount: 0,
    downloadCount: 0
  };

  var root = document.documentElement;

  function setDataset(key, value) {
    root.dataset[key] = String(value);
  }

  function setBusy(busy) {
    setDataset('sheetBusy', busy ? 'true' : 'false');
  }

  /* ---------------- 알림 · 상태 문구 ---------------- */

  function showAlert(messages) {
    while (el.alert.firstChild) el.alert.removeChild(el.alert.firstChild);
    var list = Array.isArray(messages) ? messages : [messages];
    list.forEach(function (msg) {
      var p = document.createElement('p');
      p.textContent = msg;
      el.alert.appendChild(p);
    });
    el.alert.hidden = false;
  }

  function clearAlert() {
    el.alert.hidden = true;
    while (el.alert.firstChild) el.alert.removeChild(el.alert.firstChild);
  }

  function setStatus(text, kind) {
    el.actionStatus.textContent = text || '';
    el.actionStatus.classList.remove('is-error', 'is-warn');
    if (kind === 'error') el.actionStatus.classList.add('is-error');
    if (kind === 'warn') el.actionStatus.classList.add('is-warn');
    el.actionStatus.hidden = !text;
  }

  /* ---------------- 파일 불러오기 ---------------- */

  function resetState(keepStatus) {
    state.sourceName = '';
    state.sourceSize = 0;
    state.sourceKind = '';
    state.fileExt = '';
    state.fileBytes = null;
    state.workbook = null;
    state.sheetNames = [];
    state.sheetIndex = 0;
    state.encodingUsed = '';
    state.encodingBom = false;
    state.encodingSuspicious = false;
    state.rawRows = [];
    state.columns = [];
    state.excludedCols = {};
    state.result = null;
    if (!keepStatus) setStatus('');
  }

  function clearFileSelection() {
    state.fileBytes = null;
    state.workbook = null;
    state.sheetNames = [];
    state.sheetIndex = 0;
    state.rawRows = [];
    state.columns = [];
    state.excludedCols = {};
    state.result = null;
  }

  function handleFiles(fileList) {
    clearAlert();
    var file = fileList && fileList[0];
    if (!file) return;
    var ext = Core.getExtension(file.name);
    if (!ALLOWED_EXT[ext]) {
      showAlert('지원하지 않는 파일 형식입니다. .xlsx, .xls, .csv, .tsv, .json 파일을 올려 주세요.');
      return;
    }
    if (file.size > MAX_FILE_BYTES) {
      showAlert('파일이 너무 큽니다. 최대 50MB까지 처리할 수 있습니다. (현재 ' + Core.formatBytes(file.size) + ')');
      return;
    }
    if (file.size === 0) {
      showAlert('빈 파일입니다. 내용이 있는 파일을 올려 주세요.');
      return;
    }
    setBusy(true);
    setStatus('파일을 읽는 중…');
    var reader = new FileReader();
    reader.onerror = function () {
      setBusy(false);
      setStatus('');
      showAlert('파일을 읽지 못했습니다. 다시 시도해 주세요.');
    };
    reader.onload = function () {
      var buf = reader.result;
      try {
        loadFileBuffer(file.name, file.size, ext, buf);
      } catch (e) {
        setBusy(false);
        setStatus('');
        showAlert(e && e.message ? e.message : '파일을 처리하지 못했습니다.');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function loadFileBuffer(name, size, ext, buf) {
    var bytes = new Uint8Array(buf);
    if (ext === 'xlsx' || ext === 'xls') {
      if (!XLSX || typeof XLSX.read !== 'function') {
        throw new Error('엑셀 처리 라이브러리를 불러오지 못했습니다. 페이지를 새로 고쳐 주세요.');
      }
      /* 엑셀 컨테이너 서명 확인 — 손상된 파일이 텍스트 표로 잘못 읽히지 않게 한다 */
      var isZip = bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4B;
      var isOle = bytes.length > 8 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
      if (ext === 'xlsx' ? !isZip : !(isOle || isZip)) {
        throw new Error('엑셀 파일을 읽지 못했습니다. 손상되었거나 지원하지 않는 형식일 수 있습니다.');
      }
      var wb;
      try {
        wb = XLSX.read(bytes, { type: 'array', cellDates: true });
      } catch (e) {
        throw new Error('엑셀 파일을 읽지 못했습니다. 손상되었거나 지원하지 않는 형식일 수 있습니다.');
      }
      if (!wb || !wb.SheetNames || wb.SheetNames.length === 0) {
        throw new Error('엑셀 파일에 시트가 없습니다.');
      }
      resetState(true);
      state.sourceName = name;
      state.sourceSize = size;
      state.sourceKind = 'file';
      state.fileExt = ext;
      state.workbook = wb;
      state.sheetNames = wb.SheetNames.slice();
      state.sheetIndex = 0;
      el.sheetSelect.value = '0';
      extractWorkbookSheet(0);
      finishLoad();
      return;
    }
    /* CSV · TSV · JSON: 인코딩을 적용해 텍스트로 읽는다 */
    resetState(true);
    state.sourceName = name;
    state.sourceSize = size;
    state.sourceKind = 'file';
    state.fileExt = ext;
    state.fileBytes = bytes;
    loadTextSource();
    finishLoad();
  }

  function extractWorkbookSheet(index) {
    var wb = state.workbook;
    var sheetName = wb.SheetNames[index];
    var ws = wb.Sheets[sheetName];
    if (!ws) throw new Error('선택한 시트를 읽지 못했습니다.');
    var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    var rows = aoa.map(function (r) {
      return (r || []).map(function (v) {
        if (v == null) return '';
        if (v instanceof Date) return formatDateCell(v);
        return String(v);
      });
    });
    /* 시트 끝의 완전히 빈 행은 시트 범위 계산 때문에 붙을 수 있어 그대로 둔다(빈 행 제거 옵션이 처리) */
    state.sheetIndex = index;
    state.rawRows = Core.normalizeRows(rows);
    state.excludedCols = {};
  }

  function formatDateCell(d) {
    var y = d.getFullYear(), mo = d.getMonth() + 1, da = d.getDate();
    var hh = d.getHours(), mm = d.getMinutes(), ss = d.getSeconds();
    var date = y + '-' + (mo < 10 ? '0' : '') + mo + '-' + (da < 10 ? '0' : '') + da;
    if (hh === 0 && mm === 0 && ss === 0) return date;
    return date + ' ' + (hh < 10 ? '0' : '') + hh + ':' + (mm < 10 ? '0' : '') + mm + ':' + (ss < 10 ? '0' : '') + ss;
  }

  /** CSV/TSV/JSON 파일 바이트를 현재 인코딩 설정으로 디코딩해 표로 만든다 */
  function loadTextSource() {
    var requestedEnc = el.encodingSelect.value;
    var decoded = Core.decodeBytes(state.fileBytes, requestedEnc);
    state.encodingUsed = decoded.encoding;
    state.encodingBom = decoded.bom;
    var text = decoded.text;
    /* 자동 감지가 UTF-8(bom 없음)로 통과했어도 CP949 오탐으로 보이는 글자가 섞였으면 힌트를 띄운다 */
    state.encodingSuspicious = requestedEnc === 'auto' && decoded.encoding === 'utf-8' && !decoded.bom
      && Core.looksLikeMojibake(text);
    var ext = state.fileExt;
    var rows;
    if (ext === 'json') {
      rows = Core.parseJsonToRows(text).rows;
    } else {
      var delim = ext === 'tsv' ? '\t' : Core.detectDelimiter(text);
      if (ext === 'csv' && el.encodingSelect.value === 'auto') {
        /* 확장자가 csv여도 탭으로 구분된 파일이 가끔 있어 감지 결과를 따른다 */
        delim = Core.detectDelimiter(text);
      }
      rows = Core.parseDelimited(text, delim);
    }
    if (!rows || rows.length === 0) {
      throw new Error('파일에서 데이터를 찾지 못했습니다. 내용을 확인해 주세요.');
    }
    state.rawRows = Core.normalizeRows(rows);
    state.excludedCols = {};
  }

  function loadPasteText() {
    clearAlert();
    var text = el.pasteInput.value;
    if (!text || !text.trim()) {
      showAlert('붙여넣을 텍스트를 입력해 주세요. CSV·TSV·JSON 형식을 지원합니다.');
      return;
    }
    var format = el.pasteFormat.value;
    var kind = format;
    if (format === 'auto') {
      var t = text.replace(/^\uFEFF/, '').trim();
      if (t.charAt(0) === '[' || t.charAt(0) === '{') kind = 'json';
      else if (Core.detectDelimiter(text) === '\t') kind = 'tsv';
      else kind = 'csv';
    }
    setBusy(true);
    try {
      resetState(true);
      state.sourceName = '붙여넣은 텍스트';
      state.sourceSize = new Blob([text]).size;
      state.sourceKind = 'paste';
      state.fileExt = kind;
      state.encodingUsed = 'utf-8';
      state.encodingBom = false;
      state.encodingSuspicious = false;
      var rows;
      if (kind === 'json') {
        rows = Core.parseJsonToRows(text).rows;
      } else {
        var delim = kind === 'tsv' ? '\t' : (format === 'auto' ? Core.detectDelimiter(text) : ',');
        rows = Core.parseDelimited(text, delim);
      }
      if (!rows || rows.length === 0) throw new Error('붙여넣은 텍스트에서 데이터를 찾지 못했습니다.');
      state.rawRows = Core.normalizeRows(rows);
      state.excludedCols = {};
      finishLoad();
    } catch (e) {
      setBusy(false);
      setStatus('');
      showAlert(e && e.message ? e.message : '붙여넣은 텍스트를 처리하지 못했습니다.');
    }
  }

  function finishLoad() {
    state.lastLoadCount++;
    setDataset('loadCount', state.lastLoadCount);
    setBusy(false);
    setStatus('');
    updateFileInfo();
    rebuildAll(true);
  }

  function updateFileInfo() {
    var hasData = state.rawRows.length > 0;
    el.fileInfo.hidden = !hasData;
    if (!hasData) {
      if (el.encodingHint) { el.encodingHint.textContent = ''; el.encodingHint.hidden = true; }
      return;
    }
    el.fileName.textContent = state.sourceName;
    el.fileSize.textContent = Core.formatBytes(state.sourceSize);
    var fmt = state.sourceKind === 'paste' ? '붙여넣기 · ' + String(state.fileExt).toUpperCase() : String(state.fileExt).toUpperCase();
    el.fileFormat.textContent = fmt;
    if (state.sourceKind === 'file' && (state.fileExt === 'xlsx' || state.fileExt === 'xls')) {
      el.fileEncoding.textContent = '엑셀 내부 형식';
      el.fileEncoding.hidden = false;
    } else if (state.sourceKind === 'file') {
      var encText = Core.encodingLabel(state.encodingUsed) + ' · 자동 감지';
      if (el.encodingSelect.value !== 'auto') encText = Core.encodingLabel(state.encodingUsed) + ' · 직접 선택';
      if (state.encodingBom) encText += ' (BOM)';
      el.fileEncoding.textContent = encText;
      el.fileEncoding.hidden = false;
    } else {
      el.fileEncoding.hidden = true;
    }
    if (state.sheetNames.length > 0) {
      el.fileSheets.textContent = '시트 ' + state.sheetNames.length + '개';
      el.fileSheets.hidden = false;
    } else {
      el.fileSheets.hidden = true;
    }
    if (el.encodingHint) {
      if (state.sourceKind === 'file' && state.encodingSuspicious) {
        el.encodingHint.textContent = '한글이 깨져 보인다면 EUC-KR(CP949)을 선택해 보세요. (UTF-8로 자동 감지된 파일에 깨진 글자가 섞여 있습니다)';
        el.encodingHint.hidden = false;
      } else {
        el.encodingHint.textContent = '';
        el.encodingHint.hidden = true;
      }
    }
  }

  /* ---------------- 열 목록 · 설정 UI ---------------- */

  function clearChildren(node) {
    while (node.firstChild) node.removeChild(node.firstChild);
  }

  function updateSheetSelect() {
    clearChildren(el.sheetSelect);
    if (state.sheetNames.length <= 1) {
      el.sheetGroup.hidden = true;
      return;
    }
    el.sheetGroup.hidden = false;
    state.sheetNames.forEach(function (name, i) {
      var opt = document.createElement('option');
      opt.value = String(i);
      opt.textContent = name || ('시트 ' + (i + 1));
      el.sheetSelect.appendChild(opt);
    });
    el.sheetSelect.value = String(state.sheetIndex);
  }

  function rebuildColumnControls() {
    var cols = state.columns;
    /* 열 체크박스 */
    clearChildren(el.columnChecks);
    cols.forEach(function (col) {
      var label = document.createElement('label');
      label.className = 'check-line';
      label.setAttribute('data-col', String(col.index));
      var cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.checked = !state.excludedCols[col.index];
      cb.value = String(col.index);
      cb.id = 'col-check-' + col.index;
      cb.addEventListener('change', function () {
        if (cb.checked) delete state.excludedCols[col.index];
        else state.excludedCols[col.index] = true;
        render();
      });
      var txt = document.createElement('span');
      txt.className = 'check-text';
      var strong = document.createElement('strong');
      strong.textContent = col.letter + '열 · ' + col.name;
      txt.appendChild(strong);
      label.appendChild(cb);
      label.appendChild(txt);
      el.columnChecks.appendChild(label);
    });

    /* 정렬·중복 기준 열 선택 */
    var prevSort = el.sortCol.value;
    var prevDedupe = el.dedupeCol.value;
    clearChildren(el.sortCol);
    var optNone = document.createElement('option');
    optNone.value = '';
    optNone.textContent = '정렬 안 함';
    el.sortCol.appendChild(optNone);
    cols.forEach(function (col) {
      var o = document.createElement('option');
      o.value = String(col.index);
      o.textContent = col.letter + '열 · ' + col.name;
      el.sortCol.appendChild(o);
    });
    el.sortCol.value = optionExists(el.sortCol, prevSort) ? prevSort : '';
    if (el.sortCol.value !== prevSort) el.sortDir.value = 'asc';

    clearChildren(el.dedupeCol);
    cols.forEach(function (col) {
      var o = document.createElement('option');
      o.value = String(col.index);
      o.textContent = col.letter + '열 · ' + col.name;
      el.dedupeCol.appendChild(o);
    });
    el.dedupeCol.value = optionExists(el.dedupeCol, prevDedupe) ? prevDedupe : (cols.length ? '0' : '');
    el.dedupeColGroup.hidden = el.dedupeMode.value !== 'column';
  }

  function optionExists(select, value) {
    if (value === '' || value == null) return false;
    for (var i = 0; i < select.options.length; i++) {
      if (select.options[i].value === value) return true;
    }
    return false;
  }

  function updateOptionVisibility() {
    var format = el.formatSelect.value;
    el.bomGroup.hidden = !(format === 'csv' || format === 'tsv');
    el.jsonGroup.hidden = format !== 'json';
    el.dedupeColGroup.hidden = !(el.optDedupe.checked && el.dedupeMode.value === 'column');
    updateMoreBadge();
  }

  /* 접힌 '추가 정리 옵션' 안에 어떤 설정이 켜져 있는지 배지로 알린다 */
  function updateMoreBadge() {
    if (!el.moreBadge) return;
    var active = 0;
    if (el.optDedupe.checked) active++;
    if (el.sortCol.value !== '') active++;
    if (el.filterText.value.trim() !== '') active++;
    if (currentExcluded().length > 0) active++;
    if (active > 0) {
      el.moreBadge.textContent = '적용 중 ' + active;
      el.moreBadge.hidden = false;
      if (el.moreOptions) el.moreOptions.classList.add('is-active');
    } else {
      el.moreBadge.textContent = '';
      el.moreBadge.hidden = true;
      if (el.moreOptions) el.moreOptions.classList.remove('is-active');
    }
  }

  /* ---------------- 파이프라인 실행 · 화면 그리기 ---------------- */

  function rebuildAll(resetColumns) {
    var rows = state.rawRows;
    var hasHeader = el.optHeader.checked;
    var width = Core.tableWidth(rows);
    var headerRow = hasHeader && rows.length > 0 ? rows[0] : null;
    state.columns = Core.buildColumns(width, headerRow, hasHeader);
    if (resetColumns) state.excludedCols = {};
    /* 열 수가 줄었으면 제외 목록 정리 */
    Object.keys(state.excludedCols).forEach(function (k) {
      if (Number(k) >= width) delete state.excludedCols[k];
    });
    updateSheetSelect();
    rebuildColumnControls();
    updateOptionVisibility();
    render();
  }

  function currentExcluded() {
    return Object.keys(state.excludedCols).map(function (k) { return Number(k); });
  }

  function render() {
    updateOptionVisibility();
    var hasData = state.rawRows.length > 0;
    if (!hasData) {
      state.result = null;
      renderEmpty();
      return;
    }
    var sortedColVal = el.sortCol.value;
    var result = Core.processTable({
      rows: state.rawRows,
      hasHeader: el.optHeader.checked,
      removeEmpty: el.optEmpty.checked,
      dedupe: el.optDedupe.checked,
      dedupeMode: el.dedupeMode.value,
      dedupeCol: Number(el.dedupeCol.value || 0),
      sortCol: sortedColVal === '' ? null : Number(sortedColVal),
      sortDir: el.sortDir.value,
      filterText: el.filterText.value,
      excludedCols: currentExcluded()
    });
    state.result = result;
    renderStats(result);
    renderPreview(result);
    renderSummary(result);
    updateActionButtons(result);
    state.renderCount++;
    setDataset('renderCount', state.renderCount);
  }

  function renderEmpty() {
    el.previewEmpty.hidden = false;
    el.previewArea.hidden = true;
    el.previewCaption.textContent = '';
    el.resultSummary.textContent = state.rawRows.length === 0 ? '아직 불러온 데이터가 없습니다. 아래 안내를 따라 파일을 올리거나 텍스트를 붙여넣어 주세요.' : '';
    el.statSourceRows.textContent = '0';
    el.statSourceSub.textContent = '헤더 제외';
    el.statResultRows.textContent = '0';
    el.statCols.textContent = '0';
    el.statColsSub.textContent = '원본 0열';
    el.statEmpty.textContent = '0';
    el.statDup.textContent = '0';
    el.statFilter.textContent = '0';
    el.downloadBtn.disabled = true;
    el.copyBtn.disabled = true;
    el.resetBtn.disabled = state.rawRows.length === 0 && !state.sourceName;
    state.renderCount++;
    setDataset('renderCount', state.renderCount);
  }

  function renderStats(result) {
    var s = result.stats;
    el.statSourceRows.textContent = s.sourceRows.toLocaleString('ko-KR');
    el.statSourceSub.textContent = '헤더 제외 · 원본 ' + s.sourceCols + '열';
    el.statResultRows.textContent = s.resultRows.toLocaleString('ko-KR');
    el.statResultSub.textContent = s.hasHeader ? '헤더 1행 별도' : '헤더 없음';
    el.statCols.textContent = String(s.resultCols);
    el.statColsSub.textContent = '원본 ' + s.sourceCols + '열';
    el.statEmpty.textContent = String(s.emptyRemoved);
    el.statDup.textContent = String(s.duplicatesRemoved);
    el.statFilter.textContent = String(s.filteredOut);
  }

  function renderSummary(result) {
    var s = result.stats;
    var fmt = FORMAT_LABEL[el.formatSelect.value] || el.formatSelect.value;
    var parts = [];
    if (state.sourceName) parts.push(state.sourceName);
    parts.push('결과 ' + s.resultRows.toLocaleString('ko-KR') + '행 × ' + s.resultCols + '열');
    parts.push('출력 형식: ' + fmt);
    if (el.formatSelect.value === 'csv' && el.optBom.checked) parts.push('UTF-8 BOM 포함');
    if (el.formatSelect.value === 'csv-euckr') parts.push('EUC-KR(CP949)');
    el.resultSummary.textContent = parts.join(' · ');
  }

  function updateActionButtons(result) {
    var hasOutput = result.rows.length > 0 || !!result.header;
    el.downloadBtn.disabled = !hasOutput;
    el.copyBtn.disabled = !hasOutput;
    el.resetBtn.disabled = false;
  }

  var previewRenderToken = 0;

  function renderPreview(result) {
    var cols = state.columns;
    var included = result.colIndices;
    var token = ++previewRenderToken;

    /* thead */
    clearChildren(el.previewThead);
    var headRow = document.createElement('tr');
    var corner = document.createElement('th');
    corner.className = 'row-num';
    corner.scope = 'col';
    corner.textContent = '#';
    headRow.appendChild(corner);
    included.forEach(function (idx, pos) {
      var col = cols[idx] || { letter: Core.columnLetter(idx), name: '열 ' + Core.columnLetter(idx) };
      var th = document.createElement('th');
      th.scope = 'col';
      var headerVal = result.header ? result.header[pos] : '';
      if (result.header && String(headerVal).trim() !== '') {
        th.textContent = String(headerVal);
      } else {
        th.textContent = '열 ' + col.letter;
        th.classList.add('col-letter');
      }
      headRow.appendChild(th);
    });
    el.previewThead.appendChild(headRow);

    /* tbody — 최대 100행 */
    clearChildren(el.previewTbody);
    var limit = Math.min(result.rows.length, Core.MAX_PREVIEW_ROWS);
    for (var r = 0; r < limit; r++) {
      var tr = document.createElement('tr');
      var num = document.createElement('td');
      num.className = 'row-num';
      num.textContent = String(r + 1);
      tr.appendChild(num);
      var row = result.rows[r];
      for (var c = 0; c < included.length; c++) {
        var td = document.createElement('td');
        var val = row[c] == null ? '' : String(row[c]);
        td.textContent = val;
        if (val === '') td.classList.add('is-empty');
        else if (Core.parseNumberLoose(val) !== null) td.classList.add('is-num');
        if (/[\r\n]/.test(val)) {
          td.classList.add('has-newline'); /* 셀 안 줄바꿈을 pre-wrap 으로 그대로 보여 준다 */
          td.title = val;
        } else if (val.length > 60) {
          td.classList.add('is-long');
          td.title = val;
        }
        tr.appendChild(td);
      }
      el.previewTbody.appendChild(tr);
    }

    /* 표가 아주 커지지 않도록 100행까지만 그린다 */
    if (limit === 0) {
      var emptyTr = document.createElement('tr');
      var emptyTd = document.createElement('td');
      emptyTd.colSpan = included.length + 1;
      emptyTd.textContent = result.header ? '헤더만 있고 데이터 행이 없습니다.' : '표시할 행이 없습니다.';
      emptyTd.classList.add('is-empty');
      emptyTr.appendChild(emptyTd);
      el.previewTbody.appendChild(emptyTr);
    }

    el.previewEmpty.hidden = true;
    el.previewArea.hidden = false;
    var total = result.rows.length;
    if (total > Core.MAX_PREVIEW_ROWS) {
      el.previewCaption.textContent = '상위 ' + Core.MAX_PREVIEW_ROWS + '행만 미리 보여 드립니다. (전체 ' + total.toLocaleString('ko-KR') + '행 · 다운로드 파일에는 전체가 들어갑니다)';
    } else if (result.header) {
      el.previewCaption.textContent = '전체 ' + total.toLocaleString('ko-KR') + '행 표시 중 (첫 행은 헤더로 처리)';
    } else {
      el.previewCaption.textContent = '전체 ' + total.toLocaleString('ko-KR') + '행 표시 중 (헤더 없음)';
    }
    /* 미리보기 렌더 완료 표시(테스트 대기용) */
    setDataset('previewToken', token);
  }

  /* ---------------- 출력 파일 만들기 ---------------- */

  function baseOutputName(ext) {
    var base;
    if (state.sourceKind === 'paste' || !state.sourceName) base = 'modudot-sheet';
    else base = Core.baseName(state.sourceName);
    base = Core.sanitizeFileName(base, 'sheet');
    return base + '-modudot.' + ext;
  }

  function sheetNameForXlsx() {
    var raw = state.sheetNames[state.sheetIndex] || (state.sourceName ? Core.baseName(state.sourceName) : '') || 'Sheet1';
    var name = String(raw).replace(/[\\/?*\[\]:]/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 31);
    return name || 'Sheet1';
  }

  /* XLSX 저장 셀 값: 순수 숫자(앞자리 0 없는 정수·소수, 15자리 이하)는 숫자 타입(n)으로 보존,
     '01234' 같은 앞자리 0 문자열·긴 숫자·쉼표·날짜 등은 문자열(s)로 그대로 둔다 */
  function xlsxCellValue(v) {
    var s = String(v == null ? '' : v);
    if (!/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(s)) return s;
    if (s.length > 15) return s;
    var n = Number(s);
    if (!isFinite(n) || Math.abs(n) > 9007199254740991) return s;
    return n;
  }

  function buildOutput() {
    var result = state.result;
    if (!result) return null;
    var hasHeader = result.stats.hasHeader;
    var outRows = Core.toOutputRows(result, hasHeader);
    var format = el.formatSelect.value;
    var encoder = new TextEncoder();
    var out = { format: format, note: '', copyLabel: '' };

    if (format === 'csv' || format === 'csv-euckr') {
      var csvText = Core.toCSV(outRows, ',');
      out.copyText = csvText;
      out.copyLabel = 'CSV';
      if (format === 'csv') {
        var bom = el.optBom.checked ? '\uFEFF' : '';
        out.bytes = encoder.encode(bom + csvText);
        out.mime = 'text/csv;charset=utf-8';
        out.filename = baseOutputName('csv');
      } else {
        var enc = Euckr.encode(csvText);
        out.bytes = enc.bytes;
        out.mime = 'text/csv';
        out.filename = baseOutputName('csv');
        if (enc.unencodable > 0) {
          out.note = 'CP949로 표현할 수 없는 글자 ' + enc.unencodable + '개는 ?로 바꿔 저장했습니다.';
        }
      }
      return out;
    }
    if (format === 'tsv') {
      var tsvText = Core.toTSV(outRows);
      var tsvBom = el.optBom.checked ? '\uFEFF' : '';
      out.bytes = encoder.encode(tsvBom + tsvText);
      out.copyText = tsvText;
      out.copyLabel = 'TSV';
      out.mime = 'text/tab-separated-values;charset=utf-8';
      out.filename = baseOutputName('tsv');
      return out;
    }
    if (format === 'json') {
      var jsonText = Core.rowsToJson(result.rows, hasHeader ? result.header : null, el.optJsonPretty.checked);
      out.bytes = encoder.encode(jsonText);
      out.copyText = jsonText;
      out.copyLabel = 'JSON';
      out.mime = 'application/json;charset=utf-8';
      out.filename = baseOutputName('json');
      return out;
    }
    /* XLSX */
    if (!XLSX || typeof XLSX.write !== 'function') {
      throw new Error('엑셀 처리 라이브러리를 불러오지 못했습니다. 페이지를 새로 고쳐 주세요.');
    }
    var ws = XLSX.utils.aoa_to_sheet(outRows.map(function (r) { return r.map(xlsxCellValue); }));
    /* 열 너비 지정(내용 길이 기준, 최대 40) */
    var widths = [];
    for (var c = 0; c < result.stats.resultCols; c++) {
      var maxLen = 6;
      for (var r = 0; r < outRows.length; r++) {
        var len = String(outRows[r][c] == null ? '' : outRows[r][c]).length;
        if (len > maxLen) maxLen = len;
        if (maxLen >= 40) { maxLen = 40; break; }
      }
      widths.push({ wch: maxLen + 2 });
    }
    ws['!cols'] = widths;
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetNameForXlsx());
    var arr = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    out.bytes = arr instanceof Uint8Array ? arr : new Uint8Array(arr);
    out.copyText = Core.toTSV(outRows);
    out.copyLabel = 'TSV (엑셀에 붙여넣기용)';
    out.mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    out.filename = baseOutputName('xlsx');
    return out;
  }

  function triggerDownload(bytes, filename, mime) {
    var blob = new Blob([bytes], { type: mime });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    window.setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
    state.downloadCount++;
    setDataset('downloadCount', state.downloadCount);
    setDataset('lastDownload', filename);
  }

  function onDownload() {
    clearAlert();
    var out;
    try {
      out = buildOutput();
    } catch (e) {
      setStatus(e && e.message ? e.message : '출력 파일을 만들지 못했습니다.', 'error');
      return;
    }
    if (!out) return;
    try {
      triggerDownload(out.bytes, out.filename, out.mime);
    } catch (e) {
      setStatus('다운로드를 시작하지 못했습니다. 브라우저 설정을 확인해 주세요.', 'error');
      return;
    }
    var msg = '⬇ ' + out.filename + ' (' + Core.formatBytes(out.bytes.length) + ') 다운로드를 시작했습니다.';
    if (out.note) {
      setStatus(msg + ' ' + out.note, 'warn');
      showAlert(out.note);
    } else {
      setStatus(msg);
    }
  }

  function legacyCopy(text) {
    var ta = document.createElement('textarea');
    ta.value = text;
    ta.setAttribute('readonly', 'readonly');
    ta.style.position = 'fixed';
    ta.style.top = '-1000px';
    ta.style.left = '-1000px';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.focus();
    ta.select();
    var ok = false;
    try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
    document.body.removeChild(ta);
    return ok;
  }

  function onCopy() {
    clearAlert();
    var out;
    try {
      out = buildOutput();
    } catch (e) {
      setStatus(e && e.message ? e.message : '복사할 내용을 만들지 못했습니다.', 'error');
      return;
    }
    if (!out) return;
    var text = out.copyText || '';
    function done(ok) {
      if (ok) {
        setStatus('📋 ' + out.copyLabel + ' 형식으로 클립보드에 복사했습니다. (' + text.length.toLocaleString('ko-KR') + '자)');
        setDataset('lastCopy', 'ok');
      } else {
        setStatus('클립보드에 복사하지 못했습니다. 브라우저가 클립보드 접근을 막았을 수 있습니다.', 'error');
        setDataset('lastCopy', 'fail');
      }
    }
    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
      navigator.clipboard.writeText(text).then(function () { done(true); }, function () {
        done(legacyCopy(text));
      });
    } else {
      done(legacyCopy(text));
    }
  }

  /* ---------------- 초기화 · 이벤트 연결 ---------------- */

  function resetAll() {
    clearAlert();
    setStatus('');
    resetState(true);
    state.excludedCols = {};
    state.columns = [];
    el.fileInput.value = '';
    el.pasteInput.value = '';
    el.encodingSelect.value = 'auto';
    el.optHeader.checked = true;
    el.optEmpty.checked = true;
    el.optDedupe.checked = false;
    el.dedupeMode.value = 'all';
    el.sortDir.value = 'asc';
    el.filterText.value = '';
    el.formatSelect.value = 'csv';
    el.optBom.checked = true;
    el.optJsonPretty.checked = true;
    el.sheetGroup.hidden = true;
    clearChildren(el.columnChecks);
    clearChildren(el.sortCol);
    clearChildren(el.dedupeCol);
    clearChildren(el.previewThead);
    clearChildren(el.previewTbody);
    updateFileInfo();
    updateOptionVisibility();
    render();
    el.resetBtn.disabled = true;
  }

  function bindEvents() {
    /* 드롭존 */
    el.dropzone.addEventListener('click', function (e) {
      if (e.target && e.target.closest && e.target.closest('button')) return;
      el.fileInput.click();
    });
    el.dropzone.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        el.fileInput.click();
      }
    });
    el.pickBtn.addEventListener('click', function (e) {
      e.stopPropagation();
      el.fileInput.click();
    });
    el.fileInput.addEventListener('change', function () {
      if (el.fileInput.files && el.fileInput.files.length) handleFiles(el.fileInput.files);
      el.fileInput.value = '';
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
        el.dropzone.classList.remove('is-dragover');
      });
    });
    el.dropzone.addEventListener('drop', function (e) {
      e.preventDefault();
      e.stopPropagation();
      el.dropzone.classList.remove('is-dragover');
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) handleFiles(e.dataTransfer.files);
    });

    /* 붙여넣기 */
    el.pasteLoad.addEventListener('click', loadPasteText);
    el.pasteInput.addEventListener('keydown', function (e) {
      if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') {
        e.preventDefault();
        loadPasteText();
      }
    });

    /* 시트 선택 */
    el.sheetSelect.addEventListener('change', function () {
      clearAlert();
      try {
        extractWorkbookSheet(Number(el.sheetSelect.value) || 0);
        setStatus('');
        updateFileInfo();
        rebuildAll(true);
      } catch (e) {
        showAlert(e && e.message ? e.message : '시트를 읽지 못했습니다.');
      }
    });

    /* 인코딩 변경 → csv/tsv/json 파일을 다시 읽는다 */
    el.encodingSelect.addEventListener('change', function () {
      clearAlert();
      if (state.sourceKind === 'file' && state.fileBytes && ['csv', 'tsv', 'json'].indexOf(state.fileExt) !== -1) {
        setBusy(true);
        try {
          loadTextSource();
          setBusy(false);
          setStatus('');
          updateFileInfo();
          rebuildAll(true);
        } catch (e) {
          setBusy(false);
          setStatus('');
          showAlert(e && e.message ? e.message : '인코딩을 바꿔 읽지 못했습니다.');
        }
      }
    });

    /* 데이터 정리 옵션 */
    el.optHeader.addEventListener('change', function () {
      rebuildAll(false);
    });
    el.optEmpty.addEventListener('change', render);
    el.optDedupe.addEventListener('change', function () {
      updateOptionVisibility();
      render();
    });
    el.dedupeMode.addEventListener('change', function () {
      updateOptionVisibility();
      render();
    });
    el.dedupeCol.addEventListener('change', render);
    el.sortCol.addEventListener('change', render);
    el.sortDir.addEventListener('change', render);
    el.filterText.addEventListener('input', render);

    el.colAll.addEventListener('click', function () {
      state.excludedCols = {};
      state.columns.forEach(function (c) {
        var cb = $('col-check-' + c.index);
        if (cb) cb.checked = true;
      });
      render();
    });
    el.colNone.addEventListener('click', function () {
      state.columns.forEach(function (c) {
        state.excludedCols[c.index] = true;
        var cb = $('col-check-' + c.index);
        if (cb) cb.checked = false;
      });
      render();
    });

    /* 출력 형식 */
    el.formatSelect.addEventListener('change', function () {
      setStatus('');
      render();
    });
    el.optBom.addEventListener('change', render);
    el.optJsonPretty.addEventListener('change', render);

    el.downloadBtn.addEventListener('click', onDownload);
    el.copyBtn.addEventListener('click', onCopy);
    el.resetBtn.addEventListener('click', resetAll);
  }

  function init() {
    el.dropzone = $('dropzone');
    el.pickBtn = $('pick-btn');
    el.fileInput = $('file-input');
    el.alert = $('file-alert');
    el.fileInfo = $('file-info');
    el.fileName = $('file-name');
    el.fileSize = $('file-size');
    el.fileFormat = $('file-format');
    el.fileEncoding = $('file-encoding');
    el.fileSheets = $('file-sheets');
    el.encodingHint = $('encoding-hint');
    el.pasteInput = $('paste-input');
    el.pasteFormat = $('paste-format');
    el.pasteLoad = $('paste-load');
    el.sheetGroup = $('sheet-group');
    el.sheetSelect = $('sheet-select');
    el.encodingSelect = $('encoding-select');
    el.optHeader = $('opt-header');
    el.optEmpty = $('opt-empty');
    el.optDedupe = $('opt-dedupe');
    el.dedupeMode = $('dedupe-mode');
    el.dedupeColGroup = $('dedupe-col-group');
    el.dedupeCol = $('dedupe-col');
    el.sortCol = $('sort-col');
    el.sortDir = $('sort-dir');
    el.filterText = $('filter-text');
    el.colAll = $('col-all');
    el.colNone = $('col-none');
    el.columnChecks = $('column-checks');
    el.formatSelect = $('format-select');
    el.bomGroup = $('bom-group');
    el.optBom = $('opt-bom');
    el.jsonGroup = $('json-group');
    el.optJsonPretty = $('opt-json-pretty');
    el.moreOptions = $('more-options');
    el.moreBadge = $('more-options-badge');
    el.downloadBtn = $('download-btn');
    el.copyBtn = $('copy-btn');
    el.resetBtn = $('reset-btn');
    el.resultSummary = $('result-summary');
    el.statSourceRows = $('stat-source-rows');
    el.statSourceSub = $('stat-source-sub');
    el.statResultRows = $('stat-result-rows');
    el.statResultSub = $('stat-result-sub');
    el.statCols = $('stat-cols');
    el.statColsSub = $('stat-cols-sub');
    el.statEmpty = $('stat-empty');
    el.statDup = $('stat-dup');
    el.statFilter = $('stat-filter');
    el.previewEmpty = $('preview-empty');
    el.previewArea = $('preview-area');
    el.previewThead = $('preview-thead');
    el.previewTbody = $('preview-tbody');
    el.previewCaption = $('preview-caption');
    el.actionStatus = $('action-status');

    bindEvents();
    updateOptionVisibility();
    renderEmpty();
    setBusy(false);
    setDataset('appReady', 'true');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
