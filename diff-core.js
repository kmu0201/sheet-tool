/* modudot 엑셀·CSV 변환기 — 두 표 비교(Diff)·키 병합(VLOOKUP 대용) 순수 함수 코어
 * 브라우저 전역(window.DiffCore)으로 동작한다. 네트워크·저장소·DOM 코드 없음.
 * 담당: 헤더 자동 정렬(이름 기준 열 합치기), 키 기준 행 대응(추가·삭제·변경·동일),
 *       변경된 셀(이전 → 이후) 계산, 필터 탭용 행 추출, 결과 CSV·XLSX 행 생성, 내장 예시 표.
 * 표 내용은 이 파일 안에서만 다뤄지며 어디에도 전송·저장하지 않는다.
 */
(function (root) {
  'use strict';

  var MAX_FILE_BYTES = 10 * 1024 * 1024; /* 10MB */
  var MAX_ROWS = 20000;
  var PREVIEW_ROWS = 100;
  var CHANGES_PREVIEW = 100;

  var STATUS_LABEL = { added: '추가', removed: '삭제', changed: '변경', same: '동일' };
  var TABS = [
    { key: 'all', label: '전체' },
    { key: 'changed', label: '변경' },
    { key: 'added', label: '추가' },
    { key: 'removed', label: '삭제' },
    { key: 'same', label: '동일' }
  ];

  var KEY_HINT = /(코드|번호|사번|학번|id|no\.?|key|sku|이메일|email|성명|이름|name|계정|아이디)/i;

  function has(obj, key) { return Object.prototype.hasOwnProperty.call(obj, key); }

  function normText(v) {
    return String(v == null ? '' : v).replace(/\u00a0/g, ' ').replace(/\r\n?/g, '\n');
  }
  function normKey(v) { return normText(v).replace(/\s+/g, ' ').trim(); }
  function normCell(v) { return normText(v).trim(); }
  function display(v) { return normText(v).trim(); }

  function isBlankRow(row) {
    if (!row) return true;
    for (var i = 0; i < row.length; i++) {
      if (row[i] != null && String(row[i]).trim() !== '') return false;
    }
    return true;
  }

  function widthOf(rows) {
    var w = 0;
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var n = r ? r.length : 0;
      var end = n;
      while (end > 0 && String(r[end - 1] == null ? '' : r[end - 1]).trim() === '') end--;
      if (end > w) w = end;
    }
    return w;
  }

  /** 열 이름이 비었거나 겹치면 '열 N'·'이름 (2)' 로 구분해 유일한 이름을 만든다. */
  function uniqueLabels(rawLabels, width) {
    var seen = {};
    var out = [];
    for (var i = 0; i < width; i++) {
      var base = normKey(rawLabels && rawLabels[i] != null ? rawLabels[i] : '');
      if (!base) base = '열 ' + (i + 1);
      var name = base;
      var n = 2;
      while (has(seen, name)) { name = base + ' (' + n + ')'; n++; }
      seen[name] = true;
      out.push(name);
    }
    return out;
  }

  /** 표의 열 정보 — 헤더가 있으면 이름(id), 없으면 위치(id) 기준. */
  function tableCols(table) {
    var rows = table.rows || [];
    var width = widthOf(rows);
    var labels;
    if (table.hasHeader) {
      labels = uniqueLabels(rows[0] || [], width);
    } else {
      labels = [];
      for (var i = 0; i < width; i++) labels.push('열 ' + (i + 1));
    }
    var ids = [];
    var seen = {};
    for (var j = 0; j < width; j++) {
      var id;
      if (table.hasHeader) {
        id = 'h:' + labels[j];
      } else {
        id = 'i:' + j;
      }
      while (has(seen, id)) id = id + '+';
      seen[id] = true;
      ids.push(id);
    }
    return { width: width, labels: labels, ids: ids };
  }

  /** 헤더 이름과 값 모양으로 비교 기준 키 열을 추정한다. */
  function guessKeyIndex(table) {
    var cols = tableCols(table);
    if (!cols.width) return -1;
    if (table.hasHeader) {
      for (var i = 0; i < cols.width; i++) {
        if (KEY_HINT.test(cols.labels[i])) return i;
      }
    }
    return 0;
  }

  /** 파일 B에서 파일 A의 키 열과 같은 이름의 열 위치 (이름이 다르면 같은 위치, 범위 밖이면 -1). */
  function matchKeyIndex(tableA, keyA, tableB) {
    var ca = tableCols(tableA);
    var cb = tableCols(tableB);
    if (keyA < 0 || keyA >= ca.width || !cb.width) return -1;
    if (tableA.hasHeader && tableB.hasHeader) {
      for (var i = 0; i < cb.width; i++) {
        if (cb.ids[i] === ca.ids[keyA]) return i;
      }
      return -1;
    }
    return keyA < cb.width ? keyA : -1;
  }

  /** 한쪽 표를 키 기준으로 색인한다. 키가 빈 행·중복 키는 건수만 세고 건너뛴다. */
  function indexSide(table, keyIdx) {
    var rows = table.rows || [];
    var start = table.hasHeader ? 1 : 0;
    var map = Object.create(null);
    var order = [];
    var dup = 0, blankKey = 0, blankRow = 0;
    for (var i = start; i < rows.length; i++) {
      var r = rows[i] || [];
      if (isBlankRow(r)) { blankRow++; continue; }
      var k = normKey(r[keyIdx]);
      if (!k) { blankKey++; continue; }
      var id = 'k:' + k;
      if (map[id] !== undefined) { dup++; continue; }
      map[id] = r;
      order.push(k);
    }
    return { map: map, order: order, dup: dup, blankKey: blankKey, blankRow: blankRow, count: order.length };
  }

  /**
   * 두 표를 키로 맞춰 비교한다.
   * @param {{rows: string[][], hasHeader: boolean}} a
   * @param {{rows: string[][], hasHeader: boolean}} b
   * @param {{keyA: number, keyB: number}} opts
   */
  function diffTables(a, b, opts) {
    var keyA = opts && opts.keyA >= 0 ? opts.keyA : 0;
    var keyB = opts && opts.keyB >= 0 ? opts.keyB : keyA;
    var ca = tableCols(a);
    var cb = tableCols(b);
    var idA = ca.ids[keyA] || '';
    var idB = cb.ids[keyB] || '';

    /* 비교할 열: A 열 순서 → B에만 있는 열. 키 열은 제외한다. */
    var columns = [];
    var colIndex = Object.create(null);
    var i;
    for (i = 0; i < ca.width; i++) {
      if (ca.ids[i] === idA) continue;
      colIndex[ca.ids[i]] = columns.length;
      columns.push({ id: ca.ids[i], label: ca.labels[i], aIdx: i, bIdx: -1 });
    }
    for (i = 0; i < cb.width; i++) {
      if (cb.ids[i] === idB) continue;
      if (has(colIndex, cb.ids[i])) {
        columns[colIndex[cb.ids[i]]].bIdx = i;
      } else {
        colIndex[cb.ids[i]] = columns.length;
        columns.push({ id: cb.ids[i], label: cb.labels[i], aIdx: -1, bIdx: i });
      }
    }

    var sideA = indexSide(a, keyA);
    var sideB = indexSide(b, keyB);

    var rows = [];
    var stats = {
      rowsA: sideA.count, rowsB: sideB.count,
      added: 0, removed: 0, changed: 0, same: 0, changedCells: 0,
      dupA: sideA.dup, dupB: sideB.dup, blankKeyA: sideA.blankKey, blankKeyB: sideB.blankKey,
      blankRowA: sideA.blankRow, blankRowB: sideB.blankRow,
      columns: columns.length,
      keyLabel: ca.labels[keyA] || ''
    };
    var k, rowA, rowB, status, cells, changedList, ci, col, va, vb, av, bv, c;

    /* A에 있는 키부터 (삭제·변경·동일) */
    for (k = 0; k < sideA.order.length; k++) {
      var key = sideA.order[k];
      rowA = sideA.map['k:' + key];
      rowB = sideB.map['k:' + key];
      cells = [];
      changedList = [];
      if (rowB === undefined) {
        status = 'removed';
        stats.removed++;
        for (ci = 0; ci < columns.length; ci++) {
          col = columns[ci];
          av = col.aIdx >= 0 ? display(rowA[col.aIdx]) : '';
          cells.push({ id: col.id, label: col.label, a: av, b: '', changed: false });
        }
      } else {
        var anyChange = false;
        for (ci = 0; ci < columns.length; ci++) {
          col = columns[ci];
          va = col.aIdx >= 0 ? normCell(rowA[col.aIdx]) : '';
          vb = col.bIdx >= 0 ? normCell(rowB[col.bIdx]) : '';
          if (va !== vb) {
            anyChange = true;
            changedList.push({ label: col.label, before: va, after: vb });
            stats.changedCells++;
          }
          cells.push({ id: col.id, label: col.label, a: va, b: vb, changed: va !== vb });
        }
        status = anyChange ? 'changed' : 'same';
        stats[status]++;
      }
      rows.push({ key: key, status: status, cells: cells, changes: changedList });
    }

    /* B에만 있는 키 (추가) */
    for (k = 0; k < sideB.order.length; k++) {
      var key2 = sideB.order[k];
      if (sideA.map['k:' + key2] !== undefined) continue;
      rowB = sideB.map['k:' + key2];
      cells = [];
      for (ci = 0; ci < columns.length; ci++) {
        col = columns[ci];
        bv = col.bIdx >= 0 ? display(rowB[col.bIdx]) : '';
        cells.push({ id: col.id, label: col.label, a: '', b: bv, changed: false });
      }
      stats.added++;
      rows.push({ key: key2, status: 'added', cells: cells, changes: [] });
    }

    /* 상태별 건수 */
    stats.total = rows.length;

    return { keyLabel: stats.keyLabel, columns: columns, rows: rows, stats: stats };
  }

  /** 필터 탭에 맞는 행만 돌려준다. */
  function filterRows(result, tab) {
    if (!result) return [];
    if (!tab || tab === 'all') return result.rows;
    return result.rows.filter(function (r) { return r.status === tab; });
  }

  function cellValue(cell, status) {
    /* 삭제된 행은 A 값, 그 밖에는 B(이후) 값. 열이 한쪽에만 있어도 자연스럽다. */
    if (status === 'removed') return cell.a;
    if (status === 'added') return cell.b;
    if (status === 'same') return cell.b || cell.a;
    return cell.changed ? cell.b : (cell.b !== '' ? cell.b : cell.a);
  }

  /** 결과 CSV·XLSX용 행 — 상태, 키, 비교 열(이후 값), 변경 내역. */
  function toResultRows(result) {
    var head = ['상태', '키'];
    result.columns.forEach(function (c) { head.push(c.label); });
    head.push('변경 내역');
    var out = [head];
    result.rows.forEach(function (r) {
      var line = [STATUS_LABEL[r.status], r.key];
      for (var i = 0; i < r.cells.length; i++) line.push(cellValue(r.cells[i], r.status));
      var note = r.changes.map(function (ch) {
        return ch.label + ': ' + (ch.before === '' ? '(빈 값)' : ch.before) + ' → ' + (ch.after === '' ? '(빈 값)' : ch.after);
      }).join(' ; ');
      line.push(note);
      out.push(line);
    });
    return out;
  }

  /** 변경된 셀만 따로 모은 목록 (키, 열, 이전 값, 이후 값). */
  function changedCellRows(result) {
    var out = [['키', '열', '이전 값', '이후 값']];
    result.rows.forEach(function (r) {
      if (r.status !== 'changed') return;
      r.changes.forEach(function (ch) {
        out.push([r.key, ch.label, ch.before, ch.after]);
      });
    });
    return out;
  }

  /* ---------------- 내장 예시 표 (가상의 상품 목록 두 달치) ---------------- */

  var SAMPLE_NAME_A = '예시-1월-상품목록.csv';
  var SAMPLE_NAME_B = '예시-2월-상품목록.csv';
  var SAMPLE_HEADER = '상품코드,상품명,단가,재고,담당팀';
  var SAMPLE_A_CSV = SAMPLE_HEADER + '\n' + [
    'P-1001,무선 마우스,12900,40,가나팀',
    'P-1002,기계식 키보드,59000,15,가나팀',
    'P-1003,USB 허브,24000,28,다라팀',
    'P-1005,모니터 받침대,31000,12,다라팀',
    'P-1006,노트북 거치대,27500,20,가나팀'
  ].join('\n') + '\n';
  var SAMPLE_B_CSV = SAMPLE_HEADER + '\n' + [
    'P-1001,무선 마우스,12900,40,가나팀',
    'P-1002,기계식 키보드,62000,15,가나팀',
    'P-1003,USB 허브,24000,25,다라팀',
    'P-1004,웹캠,48000,9,마바팀',
    'P-1006,노트북 거치대,27500,20,가나팀'
  ].join('\n') + '\n';

  var api = {
    MAX_FILE_BYTES: MAX_FILE_BYTES,
    MAX_ROWS: MAX_ROWS,
    PREVIEW_ROWS: PREVIEW_ROWS,
    CHANGES_PREVIEW: CHANGES_PREVIEW,
    STATUS_LABEL: STATUS_LABEL,
    TABS: TABS,
    SAMPLE_NAME_A: SAMPLE_NAME_A,
    SAMPLE_NAME_B: SAMPLE_NAME_B,
    SAMPLE_A_CSV: SAMPLE_A_CSV,
    SAMPLE_B_CSV: SAMPLE_B_CSV,
    normText: normText,
    normKey: normKey,
    normCell: normCell,
    isBlankRow: isBlankRow,
    widthOf: widthOf,
    uniqueLabels: uniqueLabels,
    tableCols: tableCols,
    guessKeyIndex: guessKeyIndex,
    matchKeyIndex: matchKeyIndex,
    diffTables: diffTables,
    filterRows: filterRows,
    toResultRows: toResultRows,
    changedCellRows: changedCellRows
  };

  root.DiffCore = api;
})(typeof window !== 'undefined' ? window : this);
