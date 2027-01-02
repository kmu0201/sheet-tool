/* modudot 엑셀·CSV 변환기 — 여러 파일 합치기 / 시트 분리 → ZIP 화면 동작
 * 모드 ① 여러 파일(최대 20개) 하나로 병합(헤더 자동 맞춤·출처 파일명 열 옵션 → CSV/XLSX)
 * 모드 ② 다중 시트 XLSX → 시트별 개별 CSV 묶음 ZIP 다운로드
 * 모든 처리는 이 브라우저 안에서만 한다. 네트워크 요청·저장소·전송 API를 쓰지 않는다.
 */
(function () {
  'use strict';

  var M = window.MergeCore;
  var S = window.SheetCore;
  var XLSX = window.XLSX;

  var ACCEPT_EXT = ['csv', 'tsv', 'xlsx', 'xls'];
  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  var el = {};
  var state = {
    mode: 'merge',
    mergeFiles: [],
    merge: null,
    encoding: 'auto',
    hasHeader: true,
    includeSource: false,
    split: null
  };
  var nextFileId = 1;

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

  function showAlert(node, messages) {
    var list = Array.isArray(messages) ? messages : [messages];
    clearChildren(node);
    list.forEach(function (msg) { node.appendChild(make('p', null, msg)); });
    node.hidden = false;
  }
  function clearAlert(node) {
    node.hidden = true;
    clearChildren(node);
  }
  function setStatus(node, text, isError) {
    node.textContent = text || '';
    node.classList.toggle('is-error', !!isError);
    node.hidden = !text;
  }

  /* ---------------- 파일 읽기 공통 ---------------- */

  function readArrayBuffer(file) {
    return new Promise(function (resolve, reject) {
      var reader = new FileReader();
      reader.onerror = function () { reject(new Error('READ_FAIL')); };
      reader.onload = function () { resolve(reader.result); };
      reader.readAsArrayBuffer(file);
    });
  }

  function xlsxSheetRows(ws) {
    var aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '', blankrows: true });
    return S.normalizeRows(aoa.map(function (r) { return (r || []).map(dateCellToString); }));
  }

  function parseTextRows(bytes, encoding) {
    var dec = S.decodeBytes(bytes, encoding);
    var delim = S.detectDelimiter(dec.text);
    var rows = S.normalizeRows(S.parseDelimited(dec.text, delim));
    return { rows: rows, dec: dec };
  }

  function readWorkbook(buf, ext) {
    if (!XLSX || typeof XLSX.read !== 'function') throw new Error('NO_XLSX');
    var bytes = new Uint8Array(buf);
    var isZip = bytes.length > 4 && bytes[0] === 0x50 && bytes[1] === 0x4B;
    var isOle = bytes.length > 8 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
    if (ext === 'xlsx' ? !isZip : !(isOle || isZip)) throw new Error('BAD_XLSX');
    var wb;
    try { wb = XLSX.read(bytes, { type: 'array', cellDates: true }); } catch (e) { throw new Error('BAD_XLSX'); }
    if (!wb || !wb.SheetNames || !wb.SheetNames.length) throw new Error('BAD_XLSX');
    return wb;
  }

  function errorMessage(e) {
    var m = e && e.message;
    if (m === 'READ_FAIL') return '파일을 읽지 못했습니다. 다시 시도해 주세요.';
    if (m === 'EMPTY_SHEET') return '표 데이터를 찾지 못했습니다. 빈 파일인지 확인해 주세요.';
    if (m === 'BAD_XLSX') return '엑셀 파일을 읽지 못했습니다. 파일이 손상되었거나 엑셀 통합 문서(.xlsx)가 아닌지 확인해 주세요.';
    if (m === 'NO_XLSX') return '엑셀을 읽는 라이브러리를 불러오지 못했습니다. 페이지를 새로고침해 주세요.';
    return '파일을 읽지 못했습니다. 파일 형식을 확인해 주세요.';
  }

  function validateFile(file) {
    var ext = S.getExtension(file.name);
    if (ACCEPT_EXT.indexOf(ext) === -1) return { ok: false, msg: '지원하지 않는 파일 형식입니다. .csv · .tsv · .xlsx 파일을 올려 주세요.' };
    if (!file.size) return { ok: false, msg: '빈 파일입니다. 내용이 들어 있는 파일을 올려 주세요.' };
    if (file.size > M.MAX_FILE_BYTES) return { ok: false, msg: '파일이 너무 큽니다. ' + S.formatBytes(M.MAX_FILE_BYTES) + ' 이하의 파일을 올려 주세요.' };
    return { ok: true, ext: ext };
  }

  /* ---------------- 모드 ① 여러 파일 합치기 ---------------- */

  function mergeFileEntry(file, ext, buf) {
    var entry;
    if (ext === 'xlsx' || ext === 'xls') {
      var wb = readWorkbook(buf, ext);
      var rows = xlsxSheetRows(wb.Sheets[wb.SheetNames[0]]);
      entry = {
        id: nextFileId++, name: file.name, size: file.size, ext: 'xlsx', format: 'XLSX',
        encLabel: '엑셀 내부 형식' + (wb.SheetNames.length > 1 ? ' · 시트 ' + wb.SheetNames.length + '개 중 첫 시트' : ''),
        rows: rows, bytes: null
      };
    } else {
      var bytes = new Uint8Array(buf);
      var parsed = parseTextRows(bytes, state.encoding);
      entry = {
        id: nextFileId++, name: file.name, size: file.size, ext: ext, format: ext === 'tsv' ? 'TSV' : 'CSV',
        encLabel: S.encodingLabel(parsed.dec.encoding) + (state.encoding === 'auto' ? ' · 자동 감지' : ' · 직접 선택'),
        rows: parsed.rows, bytes: bytes
      };
    }
    if (!entry.rows.length) throw new Error('EMPTY_SHEET');
    entry.width = M.widthOf(entry.rows);
    entry.dataRows = entry.rows.filter(function (r, i) { return !(state.hasHeader && i === 0) && !M.isBlankRow(r); }).length;
    return entry;
  }

  function loadMergeFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    if (!files.length) return;
    clearAlert(el.mergeAlert);
    var room = M.MAX_FILES - state.mergeFiles.length;
    if (room <= 0) {
      showAlert(el.mergeAlert, '파일은 한 번에 최대 ' + M.MAX_FILES + '개까지 합칠 수 있습니다. 목록에서 지우거나 새로 시작해 주세요.');
      return;
    }
    var accepted = [];
    var rejected = [];
    files.forEach(function (f) {
      var v = validateFile(f);
      if (!v.ok) rejected.push(v.msg);
      else if (accepted.length < room) accepted.push({ file: f, ext: v.ext });
    });
    if (files.length > room) rejected.push('최대 ' + M.MAX_FILES + '개까지만 담을 수 있어 나머지 ' + (files.length - room) + '개는 건너뛰었습니다.');
    if (rejected.length) showAlert(el.mergeAlert, rejected.filter(function (m, i, a) { return a.indexOf(m) === i; }));
    if (!accepted.length) return;

    setDataset('mergeBusy', 'true');
    (async function () {
      for (var i = 0; i < accepted.length; i++) {
        try {
          var buf = await readArrayBuffer(accepted[i].file);
          state.mergeFiles.push(mergeFileEntry(accepted[i].file, accepted[i].ext, buf));
        } catch (e) {
          showAlert(el.mergeAlert, accepted[i].file.name + ': ' + errorMessage(e));
        }
      }
      setDataset('mergeBusy', 'false');
      recomputeMerge();
    })();
  }

  function recomputeMerge() {
    var files = state.mergeFiles;
    renderMergeList();
    if (!files.length) {
      state.merge = null;
      renderMerge();
      return;
    }
    var tables = files.map(function (f) { return { name: f.name, rows: f.rows }; });
    state.merge = M.mergeTables(tables, { hasHeader: state.hasHeader, includeSource: state.includeSource });
    if (state.merge.stats.resultRows > M.MAX_TOTAL_ROWS) {
      showAlert(el.mergeAlert, '합친 결과가 ' + fmtNum(M.MAX_TOTAL_ROWS) + '행을 넘습니다. 파일 수를 줄여 나눠 합쳐 주세요.');
      state.merge = null;
    }
    renderMerge();
    var before = Number(document.documentElement.dataset.mergeRenderCount || '0');
    setDataset('mergeRenderCount', before + 1);
  }

  function renderMergeList() {
    clearChildren(el.mergeList);
    el.mergeList.hidden = state.mergeFiles.length === 0;
    state.mergeFiles.forEach(function (f, idx) {
      var li = document.createElement('li');
      li.className = 'ms-file-item';
      var main = make('div', 'ms-file-main');
      main.appendChild(make('strong', 'ms-file-name', f.name));
      var badges = make('div', 'badges');
      badges.appendChild(make('span', 'badge ok', f.format));
      badges.appendChild(make('span', 'badge info', f.encLabel));
      badges.appendChild(make('span', 'badge', '데이터 ' + fmtNum(f.dataRows) + '행 · ' + f.width + '열'));
      if (f.size) badges.appendChild(make('span', 'badge', S.formatBytes(f.size)));
      main.appendChild(badges);
      li.appendChild(main);
      var rm = make('button', 'btn ghost tiny ms-remove', '빼기');
      rm.type = 'button';
      rm.setAttribute('aria-label', f.name + ' 목록에서 빼기');
      rm.setAttribute('data-idx', String(idx));
      rm.addEventListener('click', function () {
        state.mergeFiles.splice(idx, 1);
        clearAlert(el.mergeAlert);
        recomputeMerge();
      });
      li.appendChild(rm);
      el.mergeList.appendChild(li);
    });
  }

  function renderMerge() {
    var merged = state.merge;
    if (!merged) {
      el.mergeEmpty.hidden = false;
      el.mergeResult.hidden = true;
      el.mergeDownload.disabled = true;
      el.mergeSummary.textContent = state.mergeFiles.length
        ? '합칠 수 있는 결과가 없습니다. 헤더 설정을 확인해 주세요.'
        : '아직 합칠 파일이 없습니다. 파일을 올리면 헤더를 자동으로 맞춰 표로 보여 드립니다.';
      return;
    }
    el.mergeEmpty.hidden = true;
    el.mergeResult.hidden = false;
    var st = merged.stats;
    el.statFiles.textContent = fmtNum(st.files);
    el.statRows.textContent = fmtNum(st.resultRows);
    el.statCols.textContent = fmtNum(st.columns);
    el.statSourceRows.textContent = fmtNum(st.sourceRows);
    el.mergeSummary.textContent = '파일 ' + st.files + '개의 헤더를 이름 기준으로 맞춰 ' + fmtNum(st.unionColumns) + '개 열로 합쳤습니다. 결과 ' +
      fmtNum(st.resultRows) + '행' + (st.includeSource ? ' · 출처 파일 열 포함' : '') + (st.blankRemoved ? ' · 빈 행 ' + st.blankRemoved + '개 제외' : '') + '.';

    clearChildren(el.mergeThead);
    clearChildren(el.mergeTbody);
    var htr = document.createElement('tr');
    merged.header.forEach(function (h) { htr.appendChild(make('th', null, h)); });
    el.mergeThead.appendChild(htr);

    var shown = merged.rows.slice(0, M.PREVIEW_ROWS);
    if (!shown.length) {
      var tr0 = document.createElement('tr');
      var td0 = make('td', 'dm-empty-cell', '헤더만 있고 데이터 행이 없습니다.');
      td0.colSpan = Math.max(1, merged.header.length);
      tr0.appendChild(td0);
      el.mergeTbody.appendChild(tr0);
    }
    shown.forEach(function (r, ri) {
      var tr = document.createElement('tr');
      if (st.includeSource) tr.className = 'ms-row-source';
      r.forEach(function (v, ci) {
        var td = make('td', null, v);
        /* 출처 파일 열은 눈에 띄게 */
        if (st.includeSource && ci === 0) td.className = 'ms-src-cell';
        tr.appendChild(td);
      });
      el.mergeTbody.appendChild(tr);
    });
    el.mergeCaption.textContent = '결과 ' + fmtNum(st.resultRows) + '행' + (st.resultRows > shown.length ? ' 중 상위 ' + shown.length + '행 표시' : ' 전체 표시') +
      ' · 헤더 ' + (st.hasHeader ? '사용(첫 행)' : '사용 안 함') + ' · 열 순서는 처음 나온 파일 기준입니다.';
    el.mergeDownload.disabled = !(st.resultRows > 0 || st.hasHeader);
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

  function onMergeDownload() {
    var merged = state.merge;
    if (!merged) return;
    var rows = M.toOutputRows(merged);
    var format = el.mergeFormat.value;
    try {
      if (format === 'xlsx') {
        var bytes = buildXlsxBytes(rows, '병합 결과');
        triggerDownload(new Blob([bytes], { type: XLSX_MIME }), '병합결과.xlsx');
        setStatus(el.mergeStatus, '병합결과.xlsx 다운로드 완료 · ' + fmtNum(merged.stats.resultRows) + '행 · 셀 값은 텍스트로 저장해 앞자리 0을 보존합니다.', false);
      } else {
        var csv = S.toCSV(rows, ',');
        var enc = new TextEncoder().encode(csv);
        triggerDownload(new Blob([new Uint8Array([0xEF, 0xBB, 0xBF]), enc], { type: 'text/csv;charset=utf-8' }), '병합결과.csv');
        setStatus(el.mergeStatus, '병합결과.csv 다운로드 완료 · ' + fmtNum(merged.stats.resultRows) + '행 · UTF-8 BOM(엑셀 한글 호환)', false);
      }
    } catch (e) {
      setStatus(el.mergeStatus, '파일을 만들지 못했습니다. 다른 형식을 골라 다시 시도해 주세요.', true);
    }
  }

  function resetMerge() {
    state.mergeFiles = [];
    state.merge = null;
    state.hasHeader = true;
    state.includeSource = false;
    state.encoding = 'auto';
    el.optHeader.checked = true;
    el.optSource.checked = false;
    el.encodingSelect.value = 'auto';
    el.mergeFiles.value = '';
    clearAlert(el.mergeAlert);
    setStatus(el.mergeStatus, '', false);
    recomputeMerge();
  }

  function loadMergeSample() {
    clearAlert(el.mergeAlert);
    state.mergeFiles = [];
    M.SAMPLE_FILES.forEach(function (sf) {
      var rows = S.normalizeRows(S.parseDelimited(sf.csv, ','));
      state.mergeFiles.push({
        id: nextFileId++, name: sf.name, size: 0, ext: 'csv', format: 'CSV(예시)', encLabel: 'UTF-8 · 예시 데이터',
        rows: rows, bytes: null, width: M.widthOf(rows),
        dataRows: rows.filter(function (r, i) { return !(state.hasHeader && i === 0) && !M.isBlankRow(r); }).length
      });
    });
    recomputeMerge();
    setStatus(el.mergeStatus, '예시 파일 3개(열 순서가 서로 다른 지출 목록)를 불러와 헤더를 맞춰 합쳤습니다.', false);
  }

  function onMergeEncodingChange() {
    state.encoding = el.encodingSelect.value;
    state.mergeFiles.forEach(function (f) {
      if (!f.bytes) return;
      try {
        var parsed = parseTextRows(f.bytes, state.encoding);
        f.rows = parsed.rows;
        f.encLabel = S.encodingLabel(parsed.dec.encoding) + (state.encoding === 'auto' ? ' · 자동 감지' : ' · 직접 선택');
      } catch (e) { /* 읽기 실패한 파일은 그대로 둔다 */ }
    });
    recomputeMerge();
    setStatus(el.mergeStatus, 'CSV 인코딩을 ' + (state.encoding === 'auto' ? '자동 감지' : S.encodingLabel(state.encoding)) + '로 다시 읽었습니다.', false);
  }

  function onMergeOptionChange() {
    state.hasHeader = el.optHeader.checked;
    state.includeSource = el.optSource.checked;
    state.mergeFiles.forEach(function (f) {
      f.dataRows = f.rows.filter(function (r, i) { return !(state.hasHeader && i === 0) && !M.isBlankRow(r); }).length;
    });
    recomputeMerge();
  }

  /* ---------------- 모드 ② 시트 분리 → ZIP ---------------- */

  function loadSplitWorkbook(wb, name, size, isSample) {
    if (wb.SheetNames.length > M.MAX_SHEETS) throw new Error('TOO_MANY_SHEETS');
    var sheets = wb.SheetNames.map(function (sn) {
      var rows = xlsxSheetRows(wb.Sheets[sn]);
      return { name: sn, rows: rows, width: M.widthOf(rows), dataRows: rows.filter(function (r) { return !M.isBlankRow(r); }).length, checked: true };
    });
    state.split = { name: name, size: size, isSample: !!isSample, sheets: sheets };
    renderSplitList();
    renderSplit();
    var before = Number(document.documentElement.dataset.splitLoadCount || '0');
    setDataset('splitLoadCount', before + 1);
  }

  function loadSplitFile(file) {
    if (!file) return;
    clearAlert(el.splitAlert);
    var ext = S.getExtension(file.name);
    if (ext !== 'xlsx' && ext !== 'xls') {
      showAlert(el.splitAlert, '시트를 나누려면 엑셀 통합 문서(.xlsx)를 올려 주세요. CSV 파일은 모드 ①에서 합칠 수 있습니다.');
      return;
    }
    if (!file.size) { showAlert(el.splitAlert, '빈 파일입니다. 내용이 들어 있는 엑셀 파일을 올려 주세요.'); return; }
    if (file.size > M.MAX_FILE_BYTES) { showAlert(el.splitAlert, '파일이 너무 큽니다. ' + S.formatBytes(M.MAX_FILE_BYTES) + ' 이하의 파일을 올려 주세요.'); return; }
    setDataset('splitBusy', 'true');
    readArrayBuffer(file).then(function (buf) {
      try {
        var wb = readWorkbook(buf, ext);
        loadSplitWorkbook(wb, file.name, file.size, false);
        setStatus(el.splitStatus, '시트 ' + wb.SheetNames.length + '개를 찾았습니다. 내보낼 시트를 고른 뒤 ZIP으로 받으세요.', false);
      } catch (e) {
        var msg = errorMessage(e);
        if (e && e.message === 'TOO_MANY_SHEETS') msg = '시트가 너무 많습니다. ' + M.MAX_SHEETS + '개 이하의 통합 문서를 올려 주세요.';
        showAlert(el.splitAlert, msg);
      } finally {
        setDataset('splitBusy', 'false');
      }
    }, function (e) {
      setDataset('splitBusy', 'false');
      showAlert(el.splitAlert, errorMessage(e));
    });
  }

  function selectedSheets() {
    if (!state.split) return [];
    return state.split.sheets.filter(function (s) { return s.checked; });
  }

  function renderSplitList() {
    clearChildren(el.sheetList);
    var sp = state.split;
    el.splitInfo.hidden = !sp;
    if (!sp) return;
    el.splitName.textContent = sp.name;
    el.splitSheetsCount.textContent = '시트 ' + sp.sheets.length + '개';
    el.splitSize.textContent = sp.size ? S.formatBytes(sp.size) : '예시 데이터';
    sp.sheets.forEach(function (sheet, idx) {
      var li = document.createElement('li');
      li.className = 'ms-sheet-item';
      var label = document.createElement('label');
      label.className = 'ms-sheet-label';
      var cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.checked = sheet.checked;
      cb.setAttribute('data-sheet-idx', String(idx));
      cb.setAttribute('aria-label', sheet.name + ' 시트 내보내기');
      cb.addEventListener('change', function () {
        sheet.checked = cb.checked;
        renderSplit();
      });
      label.appendChild(cb);
      label.appendChild(make('strong', 'ms-sheet-name', sheet.name));
      li.appendChild(label);
      li.appendChild(make('span', 'badge', '데이터 ' + fmtNum(sheet.dataRows) + '행 · ' + sheet.width + '열'));
      el.sheetList.appendChild(li);
    });
    el.sheetList.hidden = sp.sheets.length === 0;
  }

  function renderSplit() {
    var sp = state.split;
    if (!sp) {
      el.splitEmpty.hidden = false;
      el.splitResult.hidden = true;
      el.splitDownload.disabled = true;
      return;
    }
    el.splitEmpty.hidden = true;
    el.splitResult.hidden = false;
    var sel = selectedSheets();
    el.statSheetCount.textContent = fmtNum(sp.sheets.length);
    el.statSheetSelected.textContent = fmtNum(sel.length);
    el.statSheetRows.textContent = fmtNum(sel.reduce(function (a, s) { return a + s.dataRows; }, 0));
    el.statSheetCols.textContent = fmtNum(sel.length ? Math.max.apply(null, sel.map(function (s) { return s.width; })) : 0);
    var names = M.sheetCsvNames(S.baseName(sp.name) || '문서', sel.map(function (s) { return s.name; }));
    el.splitCaption.textContent = sel.length
      ? 'ZIP 안에 들어갈 CSV ' + sel.length + '개: ' + names.join(', ')
      : '내보낼 시트를 하나 이상 체크해 주세요.';
    el.splitDownload.disabled = sel.length === 0;
  }

  function onSplitDownload() {
    var sp = state.split;
    if (!sp) return;
    var sel = selectedSheets();
    if (!sel.length) return;
    try {
      var base = S.baseName(sp.name) || '문서';
      var names = M.sheetCsvNames(base, sel.map(function (s) { return s.name; }));
      var enc = new TextEncoder();
      var files = sel.map(function (sheet, i) {
        var csv = S.toCSV(sheet.rows, ',');
        var body = enc.encode(csv);
        var bytes = new Uint8Array(3 + body.length);
        bytes[0] = 0xEF; bytes[1] = 0xBB; bytes[2] = 0xBF;
        bytes.set(body, 3);
        return { name: names[i], data: bytes };
      });
      var zip = M.makeZip(files);
      var zipName = S.sanitizeFileName((sp.isSample ? '예시-3시트-매출' : base) + '-시트별CSV.zip', 'sheets-csv.zip');
      triggerDownload(new Blob([zip], { type: 'application/zip' }), zipName);
      setStatus(el.splitStatus, zipName + ' 다운로드 완료 · 시트 ' + sel.length + '개를 CSV ' + sel.length + '개로 묶었습니다(UTF-8 BOM).', false);
    } catch (e) {
      setStatus(el.splitStatus, 'ZIP 파일을 만들지 못했습니다. 다시 시도해 주세요.', true);
    }
  }

  function resetSplit() {
    state.split = null;
    el.splitFile.value = '';
    clearAlert(el.splitAlert);
    setStatus(el.splitStatus, '', false);
    renderSplitList();
    renderSplit();
  }

  function loadSplitSample() {
    clearAlert(el.splitAlert);
    if (!XLSX || typeof XLSX.utils.book_new !== 'function') {
      showAlert(el.splitAlert, '엑셀을 만드는 라이브러리를 불러오지 못했습니다. 페이지를 새로고침해 주세요.');
      return;
    }
    try {
      var wb = XLSX.utils.book_new();
      M.SAMPLE_SHEETS.forEach(function (s) {
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(s.rows), s.name);
      });
      loadSplitWorkbook(wb, '예시-3시트-매출.xlsx', 0, true);
      setStatus(el.splitStatus, '예시 통합 문서(시트 3개)를 불러왔습니다. ZIP으로 받으면 시트마다 CSV 1개씩 묶여 내려옵니다.', false);
    } catch (e) {
      showAlert(el.splitAlert, '예시 문서를 불러오지 못했습니다.');
    }
  }

  /* ---------------- 모드 전환 · 초기화 ---------------- */

  function setMode(mode) {
    state.mode = mode === 'split' ? 'split' : 'merge';
    el.modeMerge.classList.toggle('is-active', state.mode === 'merge');
    el.modeSplit.classList.toggle('is-active', state.mode === 'split');
    el.modeMerge.setAttribute('aria-selected', state.mode === 'merge' ? 'true' : 'false');
    el.modeSplit.setAttribute('aria-selected', state.mode === 'split' ? 'true' : 'false');
    el.panelMerge.hidden = state.mode !== 'merge';
    el.panelSplit.hidden = state.mode !== 'split';
    setDataset('mergeMode', state.mode);
  }

  function bindDropzone(dz, input, onFiles) {
    dz.addEventListener('click', function (e) {
      if (e.target && e.target.closest && e.target.closest('button')) return;
      input.click();
    });
    dz.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); }
    });
    ['dragenter', 'dragover'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('is-dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.remove('is-dragover'); });
    });
    dz.addEventListener('drop', function (e) {
      var files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) onFiles(files);
    });
  }

  function init() {
    el.modeMerge = $('mode-merge'); el.modeSplit = $('mode-split');
    el.panelMerge = $('panel-merge'); el.panelSplit = $('panel-split');

    el.mergeDrop = $('merge-drop'); el.mergePick = $('merge-pick'); el.mergeFiles = $('merge-files');
    el.mergeList = $('merge-list'); el.mergeAlert = $('merge-alert');
    el.encodingSelect = $('encoding-select'); el.optHeader = $('opt-header'); el.optSource = $('opt-source');
    el.mergeFormat = $('merge-format'); el.mergeDownload = $('merge-download'); el.mergeReset = $('merge-reset');
    el.mergeSample = $('merge-sample'); el.mergeStatus = $('merge-status');
    el.mergeEmpty = $('merge-empty'); el.mergeResult = $('merge-result'); el.mergeSummary = $('merge-summary');
    el.statFiles = $('stat-files'); el.statRows = $('stat-rows'); el.statCols = $('stat-cols'); el.statSourceRows = $('stat-source-rows');
    el.mergeThead = $('merge-thead'); el.mergeTbody = $('merge-tbody'); el.mergeCaption = $('merge-caption');

    el.splitDrop = $('split-drop'); el.splitPick = $('split-pick'); el.splitFile = $('split-file');
    el.splitAlert = $('split-alert'); el.splitInfo = $('split-info');
    el.splitName = $('split-name'); el.splitSheetsCount = $('split-sheets-count'); el.splitSize = $('split-size');
    el.sheetList = $('sheet-list'); el.splitEmpty = $('split-empty'); el.splitResult = $('split-result');
    el.statSheetCount = $('stat-sheet-count'); el.statSheetSelected = $('stat-sheet-selected');
    el.statSheetRows = $('stat-sheet-rows'); el.statSheetCols = $('stat-sheet-cols');
    el.splitDownload = $('split-download'); el.splitReset = $('split-reset'); el.splitSample = $('split-sample');
    el.splitStatus = $('split-status'); el.splitCaption = $('split-caption');

    el.modeMerge.addEventListener('click', function () { setMode('merge'); });
    el.modeSplit.addEventListener('click', function () { setMode('split'); });

    bindDropzone(el.mergeDrop, el.mergeFiles, loadMergeFiles);
    el.mergePick.addEventListener('click', function (e) { e.stopPropagation(); el.mergeFiles.click(); });
    el.mergeFiles.addEventListener('change', function () {
      if (el.mergeFiles.files && el.mergeFiles.files.length) loadMergeFiles(el.mergeFiles.files);
      el.mergeFiles.value = '';
    });
    el.encodingSelect.addEventListener('change', onMergeEncodingChange);
    el.optHeader.addEventListener('change', onMergeOptionChange);
    el.optSource.addEventListener('change', onMergeOptionChange);
    el.mergeDownload.addEventListener('click', onMergeDownload);
    el.mergeReset.addEventListener('click', resetMerge);
    el.mergeSample.addEventListener('click', loadMergeSample);

    bindDropzone(el.splitDrop, el.splitFile, function (files) { loadSplitFile(files[0]); });
    el.splitPick.addEventListener('click', function (e) { e.stopPropagation(); el.splitFile.click(); });
    el.splitFile.addEventListener('change', function () {
      if (el.splitFile.files && el.splitFile.files.length) loadSplitFile(el.splitFile.files[0]);
      el.splitFile.value = '';
    });
    el.splitDownload.addEventListener('click', onSplitDownload);
    el.splitReset.addEventListener('click', resetSplit);
    el.splitSample.addEventListener('click', loadSplitSample);

    setMode('merge');
    renderMergeList();
    renderMerge();
    renderSplit();
    setDataset('mergeReady', 'true');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
