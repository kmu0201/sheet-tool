/* modudot 엑셀·CSV 변환기 — 엑셀·CSV 개인정보 자동 마스킹 정리기 화면 동작
 * 파일 읽기(CSV·TSV·XLSX, EUC-KR/CP949 자동 감지) → 열 자동 감지 + 수동 유형/방식 지정
 * → 부분·전체 마스킹 미리보기(전/후 비교) → CSV/XLSX 저장.
 * 모든 처리는 이 브라우저 안에서만 한다. 네트워크 요청·저장소·전송 API를 쓰지 않는다.
 */
(function () {
  'use strict';

  var M = window.MaskCore;
  var S = window.SheetCore;
  var XLSX = window.XLSX;

  var ACCEPT_EXT = ['csv', 'tsv', 'xlsx', 'xls'];
  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  var el = {};
  var state = {
    rows: null,
    sourceName: '',
    sourceKind: '',          /* 'file' | 'sample' */
    bytes: null,
    ext: '',
    encoding: 'auto',
    hasHeader: true,
    meta: { format: '', encoding: '', size: 0 },
    detections: [],
    config: {},
    result: null
  };

  function $(id) { return document.getElementById(id); }
  function setDataset(key, value) { document.documentElement.dataset[key] = String(value); }
  function clearChildren(node) { while (node && node.firstChild) node.removeChild(node.firstChild); }
  function make(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text != null) n.textContent = text;
    return n;
  }
  function fmtNum(n) { return Math.round(Number(n) || 0).toLocaleString('ko-KR'); }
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
    list.forEach(function (msg) { el.fileAlert.appendChild(make('p', null, msg)); });
    el.fileAlert.hidden = false;
  }
  function clearAlert() { el.fileAlert.hidden = true; clearChildren(el.fileAlert); }
  function setStatus(text, isError) {
    el.status.textContent = text || '';
    el.status.classList.toggle('is-error', !!isError);
    el.status.hidden = !text;
  }

  /* ---------------- 파일 읽기 ---------------- */

  function textEncodingLabel(dec) {
    return S.encodingLabel(dec.encoding) + (state.encoding === 'auto' ? ' · 자동 감지' : ' · 직접 선택') + (dec.bom ? ' · BOM' : '');
  }

  function setRows(rows, meta) {
    state.rows = rows;
    state.meta = meta;
    state.detections = M.detectColumns(rows, state.hasHeader);
    state.config = {};
    state.detections.forEach(function (d) {
      state.config[d.index] = { type: d.suggested ? 'auto' : 'none', mode: 'partial' };
    });
    renderFileInfo();
    renderConfig();
    applyAndRender();
  }

  function renderFileInfo() {
    var rows = state.rows || [];
    var width = M.widthOf(rows);
    var dataRows = Math.max(0, rows.filter(function (r, i) { return !(state.hasHeader && i === 0) && !M.isBlankRow(r); }).length);
    el.fileName.textContent = state.sourceName || '표';
    el.fileFormat.textContent = state.meta.format || 'CSV';
    el.fileEncoding.textContent = state.meta.encoding || 'UTF-8';
    el.fileRows.textContent = '데이터 ' + fmtNum(dataRows) + '행 · ' + width + '열';
    el.fileSize.textContent = state.meta.size ? S.formatBytes(state.meta.size) : '';
    el.fileSize.hidden = !el.fileSize.textContent;
    el.fileInfo.hidden = false;
  }

  function parseTextSide(bytes, name, size, ext, format) {
    var dec = S.decodeBytes(bytes, state.encoding);
    var delim = S.detectDelimiter(dec.text);
    var rows = S.normalizeRows(S.parseDelimited(dec.text, delim));
    if (!rows.length) throw new Error('EMPTY_SHEET');
    if (rows.length > M.MAX_ROWS + 1) throw new Error('TOO_MANY_ROWS');
    state.sourceName = name;
    state.sourceKind = 'file';
    state.bytes = bytes;
    state.ext = ext;
    setRows(rows, { format: format, encoding: textEncodingLabel(dec), size: size });
  }

  function parseXlsxSide(buf, name, size, ext) {
    if (!XLSX || typeof XLSX.read !== 'function') throw new Error('NO_XLSX');
    var bytes = new Uint8Array(buf);
    var isZip = bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4B;
    var isOle = bytes.length > 8 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
    if (ext === 'xlsx' ? !isZip : !(isOle || isZip)) throw new Error('BAD_XLSX');
    var wb;
    try { wb = XLSX.read(bytes, { type: 'array', cellDates: true }); } catch (e) { throw new Error('BAD_XLSX'); }
    if (!wb || !wb.SheetNames || !wb.SheetNames.length) throw new Error('BAD_XLSX');
    var ws = wb.Sheets[wb.SheetNames[0]];
    var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    var rows = S.normalizeRows(aoa.map(function (r) { return (r || []).map(dateCellToString); }));
    if (!rows.length) throw new Error('EMPTY_SHEET');
    if (rows.length > M.MAX_ROWS + 1) throw new Error('TOO_MANY_ROWS');
    var sheetNote = wb.SheetNames.length > 1 ? ' · 시트 ' + wb.SheetNames.length + '개 중 첫 시트' : '';
    state.sourceName = name;
    state.sourceKind = 'file';
    state.bytes = null;
    state.ext = 'xlsx';
    setRows(rows, { format: 'XLSX', encoding: '엑셀 내부 형식' + sheetNote, size: size });
  }

  function errorMessage(e) {
    var m = e && e.message;
    if (m === 'EMPTY_SHEET') return '표 데이터를 찾지 못했습니다. 빈 파일인지 확인해 주세요.';
    if (m === 'TOO_MANY_ROWS') return '한 번에 마스킹할 수 있는 행 수(' + fmtNum(M.MAX_ROWS) + '행)를 넘었습니다. 파일을 나눠 주세요.';
    if (m === 'BAD_XLSX') return '엑셀 파일을 읽지 못했습니다. 파일이 손상되었거나 엑셀 통합 문서(.xlsx)가 아닌지 확인해 주세요.';
    if (m === 'NO_XLSX') return '엑셀을 읽는 라이브러리를 불러오지 못했습니다. 페이지를 새로고침해 주세요.';
    return '파일을 읽지 못했습니다. 파일 형식을 확인해 주세요.';
  }

  function loadBuffer(buf, name, size, ext) {
    setDataset('maskBusy', 'true');
    try {
      if (ext === 'xlsx' || ext === 'xls') parseXlsxSide(buf, name, size, ext);
      else parseTextSide(new Uint8Array(buf), name, size, ext, ext === 'tsv' ? 'TSV' : 'CSV');
    } catch (e) {
      showAlert(errorMessage(e));
    } finally {
      setDataset('maskBusy', 'false');
    }
  }

  function handleFile(file) {
    if (!file) return;
    var ext = S.getExtension(file.name);
    if (ACCEPT_EXT.indexOf(ext) === -1) {
      showAlert('지원하지 않는 파일 형식입니다. .csv · .tsv · .xlsx 파일을 올려 주세요.');
      return;
    }
    if (!file.size) { showAlert('빈 파일입니다. 내용이 들어 있는 파일을 올려 주세요.'); return; }
    if (file.size > M.MAX_FILE_BYTES) {
      showAlert('파일이 너무 큽니다. ' + S.formatBytes(M.MAX_FILE_BYTES) + ' 이하의 파일을 올려 주세요.');
      return;
    }
    clearAlert();
    setDataset('maskBusy', 'true');
    var reader = new FileReader();
    reader.onerror = function () { setDataset('maskBusy', 'false'); showAlert('파일을 읽지 못했습니다. 다시 시도해 주세요.'); };
    reader.onload = function () {
      loadBuffer(reader.result, file.name, file.size, ext);
      setDataset('maskBusy', 'false');
    };
    reader.readAsArrayBuffer(file);
  }

  function loadSample() {
    clearAlert();
    try {
      var rows = S.normalizeRows(S.parseDelimited(M.SAMPLE_CSV, ','));
      state.sourceName = M.SAMPLE_NAME;
      state.sourceKind = 'sample';
      state.bytes = null;
      state.ext = '';
      state.encoding = 'auto';
      el.encodingSelect.value = 'auto';
      setRows(rows, { format: 'CSV(예시)', encoding: 'UTF-8 · 예시 데이터', size: 0 });
      setStatus('가상의 연락처 명단 4행을 불러와 5개 열(휴대폰·이메일·주민번호·카드번호·계좌번호)을 자동 감지했습니다.', false);
    } catch (e) {
      showAlert('예시 데이터를 불러오지 못했습니다.');
    }
  }

  /* ---------------- 열 설정 UI ---------------- */

  function typeOptionLabel(t, det) {
    if (t === 'auto') {
      return det && det.suggested ? '자동 감지 (' + M.TYPE_LABEL[det.best] + ')' : '자동 감지 (감지 안 됨)';
    }
    if (t === 'none') return '마스킹 안 함';
    return M.TYPE_LABEL[t];
  }

  function renderConfig() {
    clearChildren(el.colConfig);
    var dets = state.detections;
    if (!dets.length) { el.colConfigWrap.hidden = true; return; }
    el.colConfigWrap.hidden = false;
    dets.forEach(function (det) {
      var row = make('div', 'mc-col-row');
      var nameBox = make('div', 'mc-col-name');
      nameBox.appendChild(make('strong', 'mc-col-label', det.label));
      if (det.suggested) {
        nameBox.appendChild(make('span', 'badge ok', M.TYPE_LABEL[det.best] + ' ' + det.matched + '/' + det.nonEmpty));
      } else if (det.matched > 0) {
        nameBox.appendChild(make('span', 'badge', '후보 ' + M.TYPE_LABEL[det.best] + ' ' + det.matched + '/' + det.nonEmpty));
      } else {
        nameBox.appendChild(make('span', 'badge', '감지 안 됨'));
      }
      row.appendChild(nameBox);

      var cfg = state.config[det.index] || { type: 'none', mode: 'partial' };

      var typeSel = document.createElement('select');
      typeSel.className = 'mc-type';
      typeSel.setAttribute('data-col', String(det.index));
      typeSel.setAttribute('aria-label', det.label + ' 마스킹 유형');
      ['auto', 'none', 'phone', 'email', 'rrn', 'card', 'account'].forEach(function (t) {
        var o = make('option', null, typeOptionLabel(t, det));
        o.value = t;
        typeSel.appendChild(o);
      });
      typeSel.value = cfg.type;
      row.appendChild(typeSel);

      var modeSel = document.createElement('select');
      modeSel.className = 'mc-mode';
      modeSel.setAttribute('data-col', String(det.index));
      modeSel.setAttribute('aria-label', det.label + ' 마스킹 방식');
      [['partial', '부분 마스킹'], ['full', '전체 가리기']].forEach(function (pair) {
        var o = make('option', null, pair[1]);
        o.value = pair[0];
        modeSel.appendChild(o);
      });
      modeSel.value = cfg.mode;
      row.appendChild(modeSel);

      typeSel.addEventListener('change', function () {
        state.config[det.index] = { type: typeSel.value, mode: modeSel.value };
        applyAndRender();
      });
      modeSel.addEventListener('change', function () {
        state.config[det.index] = { type: typeSel.value, mode: modeSel.value };
        applyAndRender();
      });

      el.colConfig.appendChild(row);
    });
  }

  /* ---------------- 적용·렌더 ---------------- */

  function applyAndRender() {
    if (!state.rows) { state.result = null; render(); return; }
    state.result = M.applyMask(state.rows, state.hasHeader, state.config, state.detections);
    render();
    var before = Number(document.documentElement.dataset.maskCount || '0');
    setDataset('maskCount', before + 1);
  }

  function render() {
    var r = state.result;
    if (!r) { renderEmpty(); return; }
    el.resultEmpty.hidden = true;
    el.resultArea.hidden = false;
    var st = r.stats;
    el.statCells.textContent = fmtNum(st.cells);
    el.statCols.textContent = fmtNum(st.columns);
    el.statRows.textContent = fmtNum(st.dataRows);
    M.TYPES.forEach(function (t) {
      var node = $('type-' + t.key);
      if (node) node.textContent = t.label + ' ' + fmtNum(st.byType[t.key] || 0);
    });
    el.summary.textContent = st.cells
      ? '데이터 ' + fmtNum(st.dataRows) + '행에서 ' + fmtNum(st.columns) + '개 열의 셀 ' + fmtNum(st.cells) + '개를 마스킹했습니다. 아래 전/후 비교와 미리보기로 확인한 뒤 저장하세요.'
      : '아직 마스킹한 셀이 없습니다. 열 설정에서 마스킹할 유형을 직접 골라 보세요.';
    el.downloadCsv.disabled = false;
    el.downloadXlsx.disabled = false;
    renderCompare(r);
    renderTable(r);
  }

  function renderEmpty() {
    el.resultEmpty.hidden = false;
    el.resultArea.hidden = true;
    el.downloadCsv.disabled = true;
    el.downloadXlsx.disabled = true;
    el.summary.textContent = '아직 불러온 표가 없습니다.';
  }

  function renderCompare(r) {
    clearChildren(el.compareList);
    var shown = r.changes.slice(0, M.CHANGES_PREVIEW);
    el.compareEmpty.hidden = shown.length > 0;
    el.compareList.hidden = shown.length === 0;
    shown.forEach(function (ch) {
      var li = document.createElement('li');
      li.className = 'mc-compare-item';
      li.appendChild(make('span', 'mc-cmp-where', '행 ' + ch.row + ' · ' + ch.colLabel));
      li.appendChild(make('span', 'badge', M.TYPE_LABEL[ch.type]));
      var pair = make('span', 'mc-cmp-pair');
      pair.appendChild(make('span', 'mask-before', ch.before));
      pair.appendChild(make('span', 'diff-arrow', '→'));
      pair.appendChild(make('span', 'mask-after', ch.after));
      li.appendChild(pair);
      el.compareList.appendChild(li);
    });
    if (r.changes.length > shown.length) {
      el.compareCaption.textContent = '마스킹한 셀 ' + fmtNum(r.changes.length) + '개 중 앞의 ' + shown.length + '개만 표시합니다. 전체 결과는 미리보기 표와 저장 파일에서 확인하세요.';
    } else if (shown.length) {
      el.compareCaption.textContent = '마스킹한 셀 ' + fmtNum(r.changes.length) + '개를 원본 → 마스킹 후 순서로 모두 표시합니다.';
    } else {
      el.compareCaption.textContent = '';
    }
    el.compareCaption.hidden = !el.compareCaption.textContent;
  }

  function renderTable(r) {
    clearChildren(el.thead);
    clearChildren(el.tbody);
    var rows = state.rows || [];
    var width = M.widthOf(rows);
    var masked = r.rows;
    var start = state.hasHeader ? 1 : 0;

    var htr = document.createElement('tr');
    if (state.hasHeader && rows[0]) {
      for (var c = 0; c < width; c++) htr.appendChild(make('th', null, String(rows[0][c] == null ? '' : rows[0][c]) || ('열 ' + (c + 1))));
    } else {
      for (var c2 = 0; c2 < width; c2++) htr.appendChild(make('th', null, '열 ' + (c2 + 1)));
    }
    el.thead.appendChild(htr);

    /* 어느 셀이 바뀌었는지 빠르게 찾기 위한 표시 */
    var changed = {};
    r.changes.forEach(function (ch) { changed[ch.rowIndex + ':' + ch.col] = true; });

    var shownData = [];
    for (var ri = start; ri < rows.length && shownData.length < M.PREVIEW_ROWS; ri++) {
      if (M.isBlankRow(rows[ri])) continue;
      shownData.push(ri);
    }
    if (!shownData.length) {
      var tr0 = document.createElement('tr');
      var td0 = make('td', 'dm-empty-cell', '마스킹할 데이터 행이 없습니다.');
      td0.colSpan = Math.max(1, width);
      tr0.appendChild(td0);
      el.tbody.appendChild(tr0);
    }
    shownData.forEach(function (ri) {
      var tr = document.createElement('tr');
      for (var c3 = 0; c3 < width; c3++) {
        var val = masked[ri] && masked[ri][c3] != null ? String(masked[ri][c3]) : '';
        if (changed[ri + ':' + c3]) {
          var td = document.createElement('td');
          td.className = 'mask-cell';
          td.appendChild(make('span', 'mask-after', val));
          tr.appendChild(td);
        } else {
          tr.appendChild(make('td', null, val));
        }
      }
      el.tbody.appendChild(tr);
    });
    var dataCount = Math.max(0, rows.filter(function (row, i) { return !(state.hasHeader && i === 0) && !M.isBlankRow(row); }).length);
    el.caption.textContent = '마스킹 후 미리보기 · 데이터 ' + fmtNum(dataCount) + '행' + (dataCount > shownData.length ? ' 중 상위 ' + shownData.length + '행 표시' : ' 전체 표시') +
      ' · 연한 주황 칸이 마스킹된 셀입니다.';
  }

  /* ---------------- 다운로드 ---------------- */

  function triggerDownload(blob, filename) {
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
    var n = Number(document.documentElement.dataset.downloadCount || '0') + 1;
    setDataset('downloadCount', n);
    setDataset('lastDownload', filename);
  }

  function buildXlsxBytes(rows, sheetName) {
    var ws = XLSX.utils.aoa_to_sheet(rows.map(function (r) { return r.map(function (v) { return String(v == null ? '' : v); }); }));
    var widths = [];
    for (var c = 0; c < rows[0].length; c++) {
      var maxLen = 6;
      for (var i = 0; i < rows.length; i++) {
        var len = String(rows[i][c] == null ? '' : rows[i][c]).length;
        if (len > maxLen) maxLen = len;
        if (maxLen >= 40) { maxLen = 40; break; }
      }
      widths.push({ wch: maxLen + 2 });
    }
    ws['!cols'] = widths;
    var wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    var arr = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    return arr instanceof Uint8Array ? arr : new Uint8Array(arr);
  }

  function outBaseName() {
    return state.sourceKind === 'sample' ? '예시-연락처-명단' : (S.baseName(state.sourceName) || '표');
  }

  function onDownloadCsv() {
    if (!state.result) return;
    var rows = M.toOutputRows(state.result);
    var csv = S.toCSV(rows, ',');
    var enc = new TextEncoder().encode(csv);
    var filename = S.sanitizeFileName(outBaseName() + '-masked.csv', 'masked.csv');
    triggerDownload(new Blob([new Uint8Array([0xEF, 0xBB, 0xBF]), enc], { type: 'text/csv;charset=utf-8' }), filename);
    setStatus(filename + ' 다운로드 완료 · 마스킹한 셀 ' + fmtNum(state.result.stats.cells) + '개 · UTF-8 BOM(엑셀 한글 호환)', false);
  }

  function onDownloadXlsx() {
    if (!state.result) return;
    if (!XLSX || typeof XLSX.write !== 'function') {
      setStatus('엑셀을 만드는 라이브러리를 불러오지 못했습니다. 페이지를 새로고침해 주세요.', true);
      return;
    }
    try {
      var rows = M.toOutputRows(state.result);
      var filename = S.sanitizeFileName(outBaseName() + '-masked.xlsx', 'masked.xlsx');
      triggerDownload(new Blob([buildXlsxBytes(rows, '마스킹 결과')], { type: XLSX_MIME }), filename);
      setStatus(filename + ' 다운로드 완료 · 마스킹한 셀 ' + fmtNum(state.result.stats.cells) + '개 · 셀 값은 텍스트로 저장해 앞자리 0을 보존합니다.', false);
    } catch (e) {
      setStatus('엑셀 파일을 만들지 못했습니다. CSV 다운로드를 이용해 주세요.', true);
    }
  }

  /* ---------------- 설정 변경 · 초기화 ---------------- */

  function onEncodingChange() {
    state.encoding = el.encodingSelect.value;
    if (!state.bytes || !state.ext) return;
    clearAlert();
    try {
      parseTextSide(state.bytes, state.sourceName, state.meta.size, state.ext, state.meta.format);
      setStatus('CSV 인코딩을 ' + (state.encoding === 'auto' ? '자동 감지' : S.encodingLabel(state.encoding)) + '로 다시 읽었습니다.', false);
    } catch (e) {
      showAlert(errorMessage(e));
    }
  }

  function onHeaderToggle() {
    state.hasHeader = el.optHeader.checked;
    if (!state.rows) return;
    state.detections = M.detectColumns(state.rows, state.hasHeader);
    state.config = {};
    state.detections.forEach(function (d) { state.config[d.index] = { type: d.suggested ? 'auto' : 'none', mode: 'partial' }; });
    renderFileInfo();
    renderConfig();
    applyAndRender();
  }

  function resetAll() {
    state.rows = null;
    state.result = null;
    state.sourceName = '';
    state.sourceKind = '';
    state.bytes = null;
    state.ext = '';
    state.encoding = 'auto';
    state.hasHeader = true;
    state.detections = [];
    state.config = {};
    el.optHeader.checked = true;
    el.encodingSelect.value = 'auto';
    el.fileInput.value = '';
    el.fileInfo.hidden = true;
    clearAlert();
    setStatus('', false);
    clearChildren(el.colConfig);
    el.colConfigWrap.hidden = true;
    renderEmpty();
  }

  /* ---------------- 초기화 ---------------- */

  function init() {
    el.dropzone = $('dropzone'); el.pickBtn = $('pick-btn'); el.fileInput = $('file-input');
    el.sampleBtn = $('sample-btn'); el.fileAlert = $('file-alert'); el.fileInfo = $('file-info');
    el.fileName = $('file-name'); el.fileFormat = $('file-format'); el.fileEncoding = $('file-encoding');
    el.fileRows = $('file-rows'); el.fileSize = $('file-size');
    el.encodingSelect = $('encoding-select'); el.optHeader = $('opt-header'); el.resetBtn = $('reset-btn');
    el.resultEmpty = $('result-empty'); el.resultArea = $('result-area'); el.summary = $('result-summary');
    el.statCells = $('stat-cells'); el.statCols = $('stat-cols'); el.statRows = $('stat-rows');
    el.typeRrn = $('type-rrn'); el.typeCard = $('type-card'); el.typePhone = $('type-phone');
    el.typeEmail = $('type-email'); el.typeAccount = $('type-account');
    el.colConfig = $('col-config'); el.colConfigWrap = $('col-config-wrap');
    el.compareList = $('compare-list'); el.compareEmpty = $('compare-empty'); el.compareCaption = $('compare-caption');
    el.thead = $('mask-thead'); el.tbody = $('mask-tbody'); el.caption = $('mask-caption');
    el.downloadCsv = $('download-csv'); el.downloadXlsx = $('download-xlsx'); el.status = $('status');

    el.pickBtn.addEventListener('click', function (e) { e.stopPropagation(); el.fileInput.click(); });
    el.dropzone.addEventListener('click', function (e) {
      if (e.target && e.target.closest && e.target.closest('button')) return;
      el.fileInput.click();
    });
    el.dropzone.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); el.fileInput.click(); }
    });
    ['dragenter', 'dragover'].forEach(function (ev) {
      el.dropzone.addEventListener(ev, function (e) { e.preventDefault(); el.dropzone.classList.add('is-dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      el.dropzone.addEventListener(ev, function (e) { e.preventDefault(); el.dropzone.classList.remove('is-dragover'); });
    });
    el.dropzone.addEventListener('drop', function (e) {
      var files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) handleFile(files[0]);
    });
    el.fileInput.addEventListener('change', function () {
      if (el.fileInput.files && el.fileInput.files.length) handleFile(el.fileInput.files[0]);
      el.fileInput.value = '';
    });
    el.sampleBtn.addEventListener('click', loadSample);
    el.encodingSelect.addEventListener('change', onEncodingChange);
    el.optHeader.addEventListener('change', onHeaderToggle);
    el.resetBtn.addEventListener('click', resetAll);
    el.downloadCsv.addEventListener('click', onDownloadCsv);
    el.downloadXlsx.addEventListener('click', onDownloadXlsx);

    resetAll();
    setDataset('maskReady', 'true');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
