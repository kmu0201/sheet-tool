/* modudot 엑셀·CSV 변환기 — 두 표 비교(Diff)·키 병합 화면 동작
 * 파일 A·B 읽기(CSV·TSV·XLSX, EUC-KR/CP949 자동 감지) → 키 열 선택 → 추가·삭제·변경 셀·동일 비교 → CSV/XLSX 저장.
 * 모든 처리는 이 브라우저 안에서만 한다. 네트워크 요청·저장소·전송 API를 쓰지 않는다.
 */
(function () {
  'use strict';

  var D = window.DiffCore;
  var S = window.SheetCore;
  var XLSX = window.XLSX;

  var ACCEPT_EXT = ['csv', 'tsv', 'xlsx', 'xls'];
  var SIDES = ['a', 'b'];
  var XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

  var el = {};
  var state = {
    a: null,
    b: null,
    keyA: -1,
    keyB: -1,
    tab: 'all',
    encoding: 'auto',
    hasHeader: true,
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
  function clearAlert() {
    el.fileAlert.hidden = true;
    clearChildren(el.fileAlert);
  }
  function setStatus(text, isError) {
    el.status.textContent = text || '';
    el.status.classList.toggle('is-error', !!isError);
    el.status.hidden = !text;
  }

  /* ---------------- 키 열 선택 ---------------- */

  function colsOf(side) {
    var f = state[side];
    if (!f) return null;
    return D.tableCols({ rows: f.rows, hasHeader: state.hasHeader });
  }

  function fillKeySelect(sel, side, value) {
    clearChildren(sel);
    var f = state[side];
    if (!f) {
      sel.appendChild(make('option', null, '파일을 먼저 불러와 주세요')).value = '-1';
      sel.disabled = true;
      return;
    }
    var cols = colsOf(side);
    for (var i = 0; i < cols.width; i++) {
      var o = make('option', null, cols.labels[i]);
      o.value = String(i);
      sel.appendChild(o);
    }
    sel.disabled = cols.width === 0;
    var v = (value != null && value >= 0 && value < cols.width) ? value : 0;
    sel.value = String(v);
  }

  /** 두 파일이 준비되면 키를 추정·대응시키고 다시 비교한다. */
  function rebuildKeys(autoGuess) {
    if (state.a) {
      var colsA = colsOf('a');
      if (autoGuess || state.keyA < 0 || state.keyA >= colsA.width) {
        state.keyA = D.guessKeyIndex({ rows: state.a.rows, hasHeader: state.hasHeader });
      }
    } else state.keyA = -1;
    fillKeySelect(el.keyA, 'a', state.keyA);
    state.keyA = state.a ? Number(el.keyA.value) : -1;

    if (state.b) {
      var colsB = colsOf('b');
      var matched = state.a ? D.matchKeyIndex({ rows: state.a.rows, hasHeader: state.hasHeader }, state.keyA, { rows: state.b.rows, hasHeader: state.hasHeader }) : -1;
      if (autoGuess || state.keyB < 0 || state.keyB >= colsB.width) {
        state.keyB = matched >= 0 ? matched : D.guessKeyIndex({ rows: state.b.rows, hasHeader: state.hasHeader });
      } else if (matched >= 0) {
        state.keyB = matched;
      }
    } else state.keyB = -1;
    fillKeySelect(el.keyB, 'b', state.keyB);
    state.keyB = state.b ? Number(el.keyB.value) : -1;
  }

  /* ---------------- 파일 읽기 ---------------- */

  function setSideInfo(side, file) {
    var info = el['info' + side.toUpperCase()];
    if (!file) { info.hidden = true; return; }
    el['name' + side.toUpperCase()].textContent = file.name;
    el['fmt' + side.toUpperCase()].textContent = file.format;
    el['enc' + side.toUpperCase()].textContent = file.encodingLabel;
    el['rows' + side.toUpperCase()].textContent = '데이터 ' + fmtNum(file.dataRows) + '행 · ' + file.width + '열';
    info.hidden = false;
  }

  function textEncodingLabel(dec) {
    return S.encodingLabel(dec.encoding) + (state.encoding === 'auto' ? ' · 자동 감지' : ' · 직접 선택') + (dec.bom ? ' · BOM' : '');
  }

  function parseTextSide(side, bytes, name, size, ext, format) {
    var dec = S.decodeBytes(bytes, state.encoding);
    var delim = S.detectDelimiter(dec.text);
    var rows = S.normalizeRows(S.parseDelimited(dec.text, delim));
    if (!rows.length) throw new Error('EMPTY_SHEET');
    if (rows.length > D.MAX_ROWS + 1) throw new Error('TOO_MANY_ROWS');
    var width = D.widthOf(rows);
    var dataRows = rows.filter(function (r, i) { return !(state.hasHeader && i === 0) && !D.isBlankRow(r); }).length;
    var f = {
      name: name, ext: ext, format: format, encodingLabel: textEncodingLabel(dec),
      size: size, bytes: bytes, rows: rows, width: width, dataRows: dataRows, isSample: false
    };
    state[side] = f;
    setSideInfo(side, f);
  }

  function parseXlsxSide(side, buf, name, size, ext) {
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
    if (rows.length > D.MAX_ROWS + 1) throw new Error('TOO_MANY_ROWS');
    var width = D.widthOf(rows);
    var dataRows = rows.filter(function (r, i) { return !(state.hasHeader && i === 0) && !D.isBlankRow(r); }).length;
    var sheetNote = wb.SheetNames.length > 1 ? ' · 시트 ' + wb.SheetNames.length + '개 중 첫 시트' : '';
    var f = {
      name: name, ext: 'xlsx', format: 'XLSX', encodingLabel: '엑셀 내부 형식' + sheetNote,
      size: size, bytes: null, rows: rows, width: width, dataRows: dataRows, isSample: false
    };
    state[side] = f;
    setSideInfo(side, f);
  }

  function errorMessage(e) {
    var m = e && e.message;
    if (m === 'EMPTY_SHEET') return '표 데이터를 찾지 못했습니다. 빈 파일인지 확인해 주세요.';
    if (m === 'TOO_MANY_ROWS') return '한 번에 비교할 수 있는 행 수(' + fmtNum(D.MAX_ROWS) + '행)를 넘었습니다. 파일을 나눠 주세요.';
    if (m === 'BAD_XLSX') return '엑셀 파일을 읽지 못했습니다. 파일이 손상되었거나 엑셀 통합 문서(.xlsx)가 아닌지 확인해 주세요.';
    if (m === 'NO_XLSX') return '엑셀을 읽는 라이브러리를 불러오지 못했습니다. 페이지를 새로고침해 주세요.';
    return '파일을 읽지 못했습니다. 파일 형식을 확인해 주세요.';
  }

  function loadBuffer(side, buf, name, size, ext) {
    setDataset('diffBusy', 'true');
    try {
      if (ext === 'xlsx' || ext === 'xls') parseXlsxSide(side, buf, name, size, ext);
      else parseTextSide(side, new Uint8Array(buf), name, size, ext, ext === 'tsv' ? 'TSV' : 'CSV');
      rebuildKeys(true);
      runDiff();
      setStatus('파일 ' + side.toUpperCase() + '을 불러왔습니다. ' + (state.a && state.b ? '두 파일을 비교했습니다.' : '반대쪽 파일도 올려 주세요.'), false);
    } catch (e) {
      showAlert(errorMessage(e));
    } finally {
      setDataset('diffBusy', 'false');
    }
  }

  function handleFile(side, file) {
    if (!file) return;
    var ext = S.getExtension(file.name);
    if (ACCEPT_EXT.indexOf(ext) === -1) {
      showAlert('지원하지 않는 파일 형식입니다. .csv · .tsv · .xlsx 파일을 올려 주세요.');
      return;
    }
    if (!file.size) {
      showAlert('빈 파일입니다. 내용이 들어 있는 파일을 올려 주세요.');
      return;
    }
    if (file.size > D.MAX_FILE_BYTES) {
      showAlert('파일이 너무 큽니다. ' + S.formatBytes(D.MAX_FILE_BYTES) + ' 이하의 파일을 올려 주세요.');
      return;
    }
    clearAlert();
    setDataset('diffBusy', 'true');
    var reader = new FileReader();
    reader.onerror = function () {
      setDataset('diffBusy', 'false');
      showAlert('파일을 읽지 못했습니다. 다시 시도해 주세요.');
    };
    reader.onload = function () {
      loadBuffer(side, reader.result, file.name, file.size, ext);
      setDataset('diffBusy', 'false');
    };
    reader.readAsArrayBuffer(file);
  }

  function loadSample() {
    clearAlert();
    try {
      var rowsA = S.normalizeRows(S.parseDelimited(D.SAMPLE_A_CSV, ','));
      var rowsB = S.normalizeRows(S.parseDelimited(D.SAMPLE_B_CSV, ','));
      state.a = {
        name: D.SAMPLE_NAME_A, ext: 'csv', format: 'CSV(예시)', encodingLabel: 'UTF-8 · 예시 데이터',
        size: 0, bytes: null, rows: rowsA, width: D.widthOf(rowsA), dataRows: 5, isSample: true
      };
      state.b = {
        name: D.SAMPLE_NAME_B, ext: 'csv', format: 'CSV(예시)', encodingLabel: 'UTF-8 · 예시 데이터',
        size: 0, bytes: null, rows: rowsB, width: D.widthOf(rowsB), dataRows: 5, isSample: true
      };
      setSideInfo('a', state.a);
      setSideInfo('b', state.b);
      rebuildKeys(true);
      runDiff();
      setStatus('예시 상품 목록 두 달치(5행씩)를 불러와 비교했습니다. 내 파일 두 개를 올리면 같은 방식으로 비교합니다.', false);
    } catch (e) {
      showAlert('예시 데이터를 불러오지 못했습니다.');
    }
  }

  /* ---------------- 비교·렌더 ---------------- */

  function runDiff() {
    if (!state.a || !state.b || state.keyA < 0 || state.keyB < 0) {
      state.result = null;
      render();
      return;
    }
    state.result = D.diffTables(
      { rows: state.a.rows, hasHeader: state.hasHeader },
      { rows: state.b.rows, hasHeader: state.hasHeader },
      { keyA: state.keyA, keyB: state.keyB }
    );
    if (D.filterRows(state.result, state.tab).length === 0 && state.tab !== 'all' && state.result.rows.length === 0) state.tab = 'all';
    var before = Number(document.documentElement.dataset.diffCount || '0');
    render();
    setDataset('diffCount', before + 1);
  }

  function render() {
    var r = state.result;
    if (!r) { renderEmpty(); return; }
    el.resultEmpty.hidden = true;
    el.resultArea.hidden = false;
    var st = r.stats;
    el.statAdded.textContent = fmtNum(st.added);
    el.statRemoved.textContent = fmtNum(st.removed);
    el.statChanged.textContent = fmtNum(st.changed);
    el.statSame.textContent = fmtNum(st.same);
    el.statCells.textContent = fmtNum(st.changedCells);
    el.summary.textContent = '키 「' + r.keyLabel + '」 기준으로 A ' + fmtNum(st.rowsA) + '행 · B ' + fmtNum(st.rowsB) +
      '행을 맞춰 비교했습니다. 추가 ' + st.added + ' · 삭제 ' + st.removed + ' · 변경 ' + st.changed + ' · 동일 ' + st.same + '.';
    renderNotes(r);
    renderTabs(r);
    renderTable(r);
    renderChanges(r);
    el.downloadCsv.disabled = false;
    el.downloadXlsx.disabled = false;
  }

  function renderEmpty() {
    el.resultEmpty.hidden = false;
    el.resultArea.hidden = true;
    el.downloadCsv.disabled = true;
    el.downloadXlsx.disabled = true;
    el.summary.textContent = '아직 비교할 두 파일이 준비되지 않았습니다.';
    clearChildren(el.notes);
  }

  function renderNotes(r) {
    clearChildren(el.notes);
    var st = r.stats;
    if (st.dupA || st.dupB) {
      el.notes.appendChild(make('p', 'dm-note', '키가 같은 행이 겹쳐 A ' + st.dupA + '건 · B ' + st.dupB + '건은 먼저 나온 행만 비교했습니다.'));
    }
    if (st.blankKeyA || st.blankKeyB) {
      el.notes.appendChild(make('p', 'dm-note', '키가 비어 있는 행 A ' + st.blankKeyA + '건 · B ' + st.blankKeyB + '건은 비교에서 건너뛰었습니다.'));
    }
    if (st.columns === 0) {
      el.notes.appendChild(make('p', 'dm-note', '키 열 말고 비교할 다른 열이 없습니다. 열이 2개 이상인 파일을 올려 주세요.'));
    }
  }

  function renderTabs(r) {
    var counts = { all: r.rows.length, changed: r.stats.changed, added: r.stats.added, removed: r.stats.removed, same: r.stats.same };
    D.TABS.forEach(function (t) {
      var btn = el.tabs[t.key];
      if (!btn) return;
      var active = state.tab === t.key;
      btn.classList.toggle('is-active', active);
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
      var c = btn.querySelector('.dm-tab-count');
      if (c) c.textContent = fmtNum(counts[t.key]);
    });
  }

  function renderTable(r) {
    var rows = D.filterRows(r, state.tab);
    var shown = rows.slice(0, D.PREVIEW_ROWS);
    clearChildren(el.thead);
    clearChildren(el.tbody);

    var htr = document.createElement('tr');
    htr.appendChild(make('th', null, '상태'));
    htr.appendChild(make('th', null, '키'));
    r.columns.forEach(function (c) { htr.appendChild(make('th', null, c.label)); });
    el.thead.appendChild(htr);

    if (!shown.length) {
      var tr0 = document.createElement('tr');
      var td0 = make('td', 'dm-empty-cell', '이 탭에 해당하는 행이 없습니다.');
      td0.colSpan = r.columns.length + 2;
      tr0.appendChild(td0);
      el.tbody.appendChild(tr0);
    }

    shown.forEach(function (row) {
      var tr = document.createElement('tr');
      tr.className = 'dm-row-' + row.status;
      var tdS = document.createElement('td');
      tdS.appendChild(make('span', 'badge dm-status s-' + row.status, D.STATUS_LABEL[row.status]));
      tr.appendChild(tdS);
      tr.appendChild(make('td', 'dm-key', row.key));
      row.cells.forEach(function (cell) {
        var td = document.createElement('td');
        if (cell.changed) {
          td.className = 'diff-cell is-changed';
          td.appendChild(make('span', 'diff-old', cell.a === '' ? '(빈 값)' : cell.a));
          td.appendChild(make('span', 'diff-arrow', '→'));
          td.appendChild(make('span', 'diff-new', cell.b === '' ? '(빈 값)' : cell.b));
        } else {
          var v = row.status === 'removed' ? cell.a : (row.status === 'added' ? cell.b : (cell.b !== '' ? cell.b : cell.a));
          td.textContent = v;
        }
        tr.appendChild(td);
      });
      el.tbody.appendChild(tr);
    });

    var tabLabel = '전체';
    D.TABS.forEach(function (t) { if (t.key === state.tab) tabLabel = t.label; });
    el.caption.textContent = '전체 ' + fmtNum(r.rows.length) + '행 중 ' + tabLabel + ' ' + fmtNum(rows.length) + '행' +
      (rows.length > shown.length ? ' · 화면에는 상위 ' + shown.length + '행까지 표시합니다.' : '');
  }

  function renderChanges(r) {
    clearChildren(el.changesList);
    var items = [];
    for (var i = 0; i < r.rows.length && items.length < D.CHANGES_PREVIEW; i++) {
      var row = r.rows[i];
      if (row.status !== 'changed') continue;
      for (var j = 0; j < row.changes.length; j++) {
        items.push({ key: row.key, label: row.changes[j].label, before: row.changes[j].before, after: row.changes[j].after });
        if (items.length >= D.CHANGES_PREVIEW) break;
      }
    }
    el.changesEmpty.hidden = items.length > 0;
    el.changesWrap.hidden = items.length === 0;
    items.forEach(function (it) {
      var li = document.createElement('li');
      li.className = 'dm-change-item';
      li.appendChild(make('span', 'dm-change-key', it.key));
      li.appendChild(make('span', 'dm-change-col', it.label));
      li.appendChild(make('span', 'diff-old', it.before === '' ? '(빈 값)' : it.before));
      li.appendChild(make('span', 'diff-arrow', '→'));
      li.appendChild(make('span', 'diff-new', it.after === '' ? '(빈 값)' : it.after));
      el.changesList.appendChild(li);
    });
    if (r.stats.changedCells > items.length) {
      el.changesCaption.textContent = '변경된 셀 ' + fmtNum(r.stats.changedCells) + '개 중 앞의 ' + items.length + '개만 표시합니다. 전체는 결과 파일에서 확인하세요.';
    } else if (items.length) {
      el.changesCaption.textContent = '변경된 셀 ' + fmtNum(r.stats.changedCells) + '개를 이전 → 이후 순서로 모두 표시합니다.';
    } else {
      el.changesCaption.textContent = '';
    }
    el.changesCaption.hidden = !el.changesCaption.textContent;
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

  function onDownloadCsv() {
    var r = state.result;
    if (!r) return;
    var rows = D.toResultRows(r);
    var csv = S.toCSV(rows, ',');
    var bytes = new TextEncoder().encode(csv);
    var blob = new Blob([new Uint8Array([0xEF, 0xBB, 0xBF]), bytes], { type: 'text/csv;charset=utf-8' });
    triggerDownload(blob, '비교결과.csv');
    setStatus('비교결과.csv 다운로드 완료 · ' + fmtNum(rows.length - 1) + '행 · UTF-8 BOM(엑셀 한글 호환)', false);
  }

  function onDownloadXlsx() {
    var r = state.result;
    if (!r) return;
    if (!XLSX || typeof XLSX.write !== 'function') {
      setStatus('엑셀을 만드는 라이브러리를 불러오지 못했습니다. 페이지를 새로고침해 주세요.', true);
      return;
    }
    var rows = D.toResultRows(r);
    try {
      var bytes = buildXlsxBytes(rows, '비교 결과');
      var blob = new Blob([bytes], { type: XLSX_MIME });
      triggerDownload(blob, '비교결과.xlsx');
      setStatus('비교결과.xlsx 다운로드 완료 · ' + fmtNum(rows.length - 1) + '행 · 셀 값은 텍스트로 저장해 앞자리 0을 보존합니다.', false);
    } catch (e) {
      setStatus('엑셀 파일을 만들지 못했습니다. CSV 다운로드를 이용해 주세요.', true);
    }
  }

  /* ---------------- 설정 변경 · 초기화 ---------------- */

  function onEncodingChange() {
    state.encoding = el.encodingSelect.value;
    if (!state.a && !state.b) return;
    try {
      SIDES.forEach(function (side) {
        var f = state[side];
        if (f && f.bytes) parseTextSide(side, f.bytes, f.name, f.size, f.ext, f.format);
      });
      rebuildKeys(false);
      runDiff();
      setStatus('CSV 인코딩을 ' + (state.encoding === 'auto' ? '자동 감지' : S.encodingLabel(state.encoding)) + '로 다시 읽었습니다.', false);
    } catch (e) {
      showAlert(errorMessage(e));
    }
  }

  function onHeaderToggle() {
    state.hasHeader = el.optHeader.checked;
    SIDES.forEach(function (side) {
      var f = state[side];
      if (!f) return;
      f.dataRows = f.rows.filter(function (r, i) { return !(state.hasHeader && i === 0) && !D.isBlankRow(r); }).length;
      setSideInfo(side, f);
    });
    rebuildKeys(true);
    runDiff();
  }

  function onKeyAChange() {
    state.keyA = Number(el.keyA.value);
    var colsB = state.b ? colsOf('b') : null;
    var matched = state.a && state.b ? D.matchKeyIndex({ rows: state.a.rows, hasHeader: state.hasHeader }, state.keyA, { rows: state.b.rows, hasHeader: state.hasHeader }) : -1;
    if (matched >= 0) {
      state.keyB = matched;
      el.keyB.value = String(state.keyB);
    } else if (colsB && (state.keyB < 0 || state.keyB >= colsB.width)) {
      state.keyB = 0;
      el.keyB.value = '0';
    }
    runDiff();
  }

  function onKeyBChange() {
    state.keyB = Number(el.keyB.value);
    runDiff();
  }

  function setTab(tab) {
    state.tab = tab;
    if (state.result) renderTabs(state.result);
    if (state.result) renderTable(state.result);
  }

  function resetAll() {
    state.a = null;
    state.b = null;
    state.keyA = -1;
    state.keyB = -1;
    state.tab = 'all';
    state.result = null;
    state.hasHeader = true;
    state.encoding = 'auto';
    el.optHeader.checked = true;
    el.encodingSelect.value = 'auto';
    el.fileA.value = '';
    el.fileB.value = '';
    setSideInfo('a', null);
    setSideInfo('b', null);
    rebuildKeys(false);
    clearAlert();
    setStatus('', false);
    renderEmpty();
  }

  /* ---------------- 초기화 ---------------- */

  function bindDropzone(side) {
    var dz = el['drop' + side.toUpperCase()];
    var input = side === 'a' ? el.fileA : el.fileB;
    var pick = side === 'a' ? el.pickA : el.pickB;
    pick.addEventListener('click', function (e) { e.stopPropagation(); input.click(); });
    dz.addEventListener('click', function () { input.click(); });
    dz.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); input.click(); }
    });
    input.addEventListener('change', function () {
      if (input.files && input.files.length) handleFile(side, input.files[0]);
    });
    ['dragenter', 'dragover'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.add('is-dragover'); });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      dz.addEventListener(ev, function (e) { e.preventDefault(); dz.classList.remove('is-dragover'); });
    });
    dz.addEventListener('drop', function (e) {
      var files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length) handleFile(side, files[0]);
    });
  }

  function init() {
    el.fileA = $('file-a'); el.fileB = $('file-b');
    el.pickA = $('pick-a'); el.pickB = $('pick-b');
    el.dropA = $('drop-a'); el.dropB = $('drop-b');
    el.infoA = $('info-a'); el.infoB = $('info-b');
    el.nameA = $('name-a'); el.nameB = $('name-b');
    el.fmtA = $('fmt-a'); el.fmtB = $('fmt-b');
    el.encA = $('enc-a'); el.encB = $('enc-b');
    el.rowsA = $('rows-a'); el.rowsB = $('rows-b');
    el.fileAlert = $('file-alert');
    el.encodingSelect = $('encoding-select');
    el.optHeader = $('opt-header');
    el.keyA = $('key-a'); el.keyB = $('key-b');
    el.sampleBtn = $('sample-btn');
    el.resetBtn = $('reset-btn');
    el.resultEmpty = $('result-empty');
    el.resultArea = $('result-area');
    el.summary = $('result-summary');
    el.notes = $('diff-notes');
    el.statAdded = $('stat-added'); el.statRemoved = $('stat-removed');
    el.statChanged = $('stat-changed'); el.statSame = $('stat-same'); el.statCells = $('stat-cells');
    el.thead = $('diff-thead'); el.tbody = $('diff-tbody'); el.caption = $('diff-caption');
    el.changesList = $('changes-list'); el.changesWrap = $('changes-wrap');
    el.changesEmpty = $('changes-empty'); el.changesCaption = $('changes-caption');
    el.downloadCsv = $('download-csv'); el.downloadXlsx = $('download-xlsx');
    el.status = $('status');
    el.tabs = {};
    Array.prototype.forEach.call(document.querySelectorAll('.dm-tab[data-tab]'), function (btn) {
      el.tabs[btn.getAttribute('data-tab')] = btn;
      btn.addEventListener('click', function () { setTab(btn.getAttribute('data-tab')); });
    });

    bindDropzone('a');
    bindDropzone('b');
    el.encodingSelect.addEventListener('change', onEncodingChange);
    el.optHeader.addEventListener('change', onHeaderToggle);
    el.keyA.addEventListener('change', onKeyAChange);
    el.keyB.addEventListener('change', onKeyBChange);
    el.sampleBtn.addEventListener('click', loadSample);
    el.resetBtn.addEventListener('click', resetAll);
    el.downloadCsv.addEventListener('click', onDownloadCsv);
    el.downloadXlsx.addEventListener('click', onDownloadXlsx);

    rebuildKeys(false);
    renderEmpty();
    setDataset('diffReady', 'true');
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
