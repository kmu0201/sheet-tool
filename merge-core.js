/* modudot 엑셀·CSV 변환기 — 여러 파일 합치기 · 시트 분리 ZIP 순수 함수 코어
 * 브라우저 전역(window.MergeCore)으로 동작한다. 네트워크·저장소·DOM 코드 없음.
 * 담당: 여러 표의 헤더 자동 맞춤(열 합집합)·출처 파일명 열 옵션 병합,
 *       시트별 CSV 파일 이름 정리, 외부 라이브러리 없이 ZIP(무압축 저장 방식) 만들기, 내장 예시.
 * 표 내용은 이 파일 안에서만 다뤄지며 어디에도 전송·저장하지 않는다.
 */
(function (root) {
  'use strict';

  var MAX_FILES = 20;
  var MAX_FILE_BYTES = 20 * 1024 * 1024; /* 파일당 20MB */
  var MAX_TOTAL_ROWS = 100000;
  var MAX_SHEETS = 50;
  var PREVIEW_ROWS = 100;
  var SOURCE_COLUMN = '출처 파일';

  function has(obj, key) { return Object.prototype.hasOwnProperty.call(obj, key); }
  function normText(v) { return String(v == null ? '' : v).replace(/\u00a0/g, ' '); }
  function normLabel(v) { return normText(v).replace(/\s+/g, ' ').trim(); }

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

  function uniqueLabels(rawLabels, width) {
    var seen = {};
    var out = [];
    for (var i = 0; i < width; i++) {
      var base = normLabel(rawLabels && rawLabels[i] != null ? rawLabels[i] : '');
      if (!base) base = '열 ' + (i + 1);
      var name = base;
      var n = 2;
      while (has(seen, name)) { name = base + ' (' + n + ')'; n++; }
      seen[name] = true;
      out.push(name);
    }
    return out;
  }

  /** 표 하나의 열 정의 — 헤더가 있으면 이름, 없으면 위치 기준. */
  function tableCols(table) {
    var rows = table.rows || [];
    var width = widthOf(rows);
    var labels;
    var ids = [];
    var i;
    if (table.hasHeader) {
      labels = uniqueLabels(rows[0] || [], width);
      for (i = 0; i < width; i++) ids.push('h:' + labels[i]);
    } else {
      labels = [];
      for (i = 0; i < width; i++) { labels.push('열 ' + (i + 1)); ids.push('i:' + i); }
    }
    return { width: width, labels: labels, ids: ids };
  }

  /**
   * 여러 표를 헤더 이름 기준으로 맞춰 하나로 합친다.
   * @param {Array<{name: string, rows: string[][]}>} tables
   * @param {{hasHeader: boolean, includeSource: boolean}} opts
   */
  function mergeTables(tables, opts) {
    var hasHeader = !!(opts && opts.hasHeader);
    var includeSource = !!(opts && opts.includeSource);
    var columns = [];          /* {id, label} — 처음 나온 순서 */
    var colIndex = Object.create(null);
    var prepared = [];
    var i, j;

    for (i = 0; i < tables.length; i++) {
      var t = tables[i];
      var cols = tableCols({ rows: t.rows, hasHeader: hasHeader });
      var map = [];
      var start = hasHeader ? 1 : 0;
      for (j = 0; j < cols.width; j++) {
        var id = cols.ids[j];
        if (!has(colIndex, id)) {
          colIndex[id] = columns.length;
          columns.push({ id: id, label: cols.labels[j] });
        }
        map.push(colIndex[id]);
      }
      var dataRows = [];
      var blank = 0;
      for (j = start; j < (t.rows || []).length; j++) {
        var r = t.rows[j] || [];
        if (isBlankRow(r)) { blank++; continue; }
        dataRows.push(r);
      }
      prepared.push({ name: t.name, map: map, width: cols.width, dataRows: dataRows, blank: blank });
    }

    var header = columns.map(function (c) { return c.label; });
    if (includeSource) header = [SOURCE_COLUMN].concat(header);

    var outRows = [];
    var blankRemoved = 0;
    var sourceRows = 0;
    for (i = 0; i < prepared.length; i++) {
      var p = prepared[i];
      blankRemoved += p.blank;
      sourceRows += p.dataRows.length;
      for (j = 0; j < p.dataRows.length; j++) {
        var src = p.dataRows[j];
        var line = [];
        if (includeSource) line.push(p.name);
        for (var c = 0; c < columns.length; c++) line.push('');
        var base = includeSource ? 1 : 0;
        for (var k = 0; k < p.width; k++) {
          line[base + p.map[k]] = normText(src[k]);
        }
        outRows.push(line);
      }
    }

    var stats = {
      files: prepared.length,
      sourceRows: sourceRows,
      resultRows: outRows.length,
      columns: header.length,
      unionColumns: columns.length,
      blankRemoved: blankRemoved,
      includeSource: includeSource,
      hasHeader: hasHeader
    };
    return { header: header, rows: outRows, stats: stats, columns: columns };
  }

  /** 결과를 파일로 저장할 행 목록 — 헤더가 있으면 첫 행에 헤더를 넣는다. */
  function toOutputRows(merged) {
    var out = [];
    if (merged.stats.hasHeader) out.push(merged.header.slice());
    for (var i = 0; i < merged.rows.length; i++) out.push(merged.rows[i].slice());
    return out;
  }

  /* ---------------- 시트별 CSV 파일 이름 ---------------- */

  function cleanFileNamePart(s) {
    var t = normLabel(s).replace(/[\\/:*?"<>|]/g, '_').replace(/^\.+/, '').replace(/\.+$/, '');
    if (!t) t = '시트';
    if (t.length > 60) t = t.slice(0, 60).trim();
    return t || '시트';
  }

  /** 시트 이름 목록 → 겹치지 않는 `<원본>-<시트>.csv` 이름 목록 */
  function sheetCsvNames(baseName, sheetNames) {
    var base = cleanFileNamePart(baseName || '시트');
    var used = Object.create(null);
    var out = [];
    for (var i = 0; i < sheetNames.length; i++) {
      var stem = base + '-' + cleanFileNamePart(sheetNames[i]);
      var name = stem + '.csv';
      var n = 2;
      while (used[name.toLowerCase()]) { name = stem + ' (' + n + ').csv'; n++; }
      used[name.toLowerCase()] = true;
      out.push(name);
    }
    return out;
  }

  /* ---------------- ZIP(무압축 저장 방식) 만들기 ---------------- */

  var CRC_TABLE = (function () {
    var table = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(u8) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }

  /**
   * files[{name, data:Uint8Array}] → ZIP 바이트(Uint8Array). 압축 없이 그대로 저장(store).
   * 파일 이름은 UTF-8 플래그(0x0800)를 켜 한글 이름도 풀리게 한다.
   */
  function makeZip(files) {
    var enc = new TextEncoder();
    var entries = [];
    var total = 0;
    var cdSize = 0;
    var i;
    for (i = 0; i < files.length; i++) {
      var data = files[i].data instanceof Uint8Array ? files[i].data : new Uint8Array(files[i].data);
      var nameBytes = enc.encode(String(files[i].name));
      var e = { nameBytes: nameBytes, data: data, crc: crc32(data), offset: 0 };
      entries.push(e);
      total += 30 + nameBytes.length + data.length;
      cdSize += 46 + nameBytes.length;
    }
    var out = new Uint8Array(total + cdSize + 22);
    var dv = new DataView(out.buffer);
    var pos = 0;
    var now = new Date();
    var dosTime = ((now.getHours() & 31) << 11) | ((now.getMinutes() & 63) << 5) | ((now.getSeconds() >> 1) & 31);
    var dosDate = (((Math.max(now.getFullYear(), 1980) - 1980) & 127) << 9) | (((now.getMonth() + 1) & 15) << 5) | (now.getDate() & 31);

    for (i = 0; i < entries.length; i++) {
      var en = entries[i];
      en.offset = pos;
      dv.setUint32(pos, 0x04034b50, true); pos += 4;
      dv.setUint16(pos, 20, true); pos += 2;        /* version needed */
      dv.setUint16(pos, 0x0800, true); pos += 2;    /* UTF-8 파일 이름 */
      dv.setUint16(pos, 0, true); pos += 2;         /* store */
      dv.setUint16(pos, dosTime, true); pos += 2;
      dv.setUint16(pos, dosDate, true); pos += 2;
      dv.setUint32(pos, en.crc, true); pos += 4;
      dv.setUint32(pos, en.data.length, true); pos += 4;
      dv.setUint32(pos, en.data.length, true); pos += 4;
      dv.setUint16(pos, en.nameBytes.length, true); pos += 2;
      dv.setUint16(pos, 0, true); pos += 2;
      out.set(en.nameBytes, pos); pos += en.nameBytes.length;
      out.set(en.data, pos); pos += en.data.length;
    }

    var cdStart = pos;
    for (i = 0; i < entries.length; i++) {
      var ce = entries[i];
      dv.setUint32(pos, 0x02014b50, true); pos += 4;
      dv.setUint16(pos, 20, true); pos += 2;        /* version made by */
      dv.setUint16(pos, 20, true); pos += 2;
      dv.setUint16(pos, 0x0800, true); pos += 2;
      dv.setUint16(pos, 0, true); pos += 2;
      dv.setUint16(pos, dosTime, true); pos += 2;
      dv.setUint16(pos, dosDate, true); pos += 2;
      dv.setUint32(pos, ce.crc, true); pos += 4;
      dv.setUint32(pos, ce.data.length, true); pos += 4;
      dv.setUint32(pos, ce.data.length, true); pos += 4;
      dv.setUint16(pos, ce.nameBytes.length, true); pos += 2;
      dv.setUint16(pos, 0, true); pos += 2;         /* extra */
      dv.setUint16(pos, 0, true); pos += 2;         /* comment */
      dv.setUint16(pos, 0, true); pos += 2;         /* disk */
      dv.setUint16(pos, 0, true); pos += 2;         /* internal attrs */
      dv.setUint32(pos, 0, true); pos += 4;         /* external attrs */
      dv.setUint32(pos, ce.offset, true); pos += 4;
      out.set(ce.nameBytes, pos); pos += ce.nameBytes.length;
    }

    dv.setUint32(pos, 0x06054b50, true); pos += 4;
    dv.setUint16(pos, 0, true); pos += 2;
    dv.setUint16(pos, 0, true); pos += 2;
    dv.setUint16(pos, entries.length, true); pos += 2;
    dv.setUint16(pos, entries.length, true); pos += 2;
    dv.setUint32(pos, cdSize, true); pos += 4;
    dv.setUint32(pos, cdStart, true); pos += 4;
    dv.setUint16(pos, 0, true); pos += 2;
    return out;
  }

  /* ---------------- 내장 예시 (가상의 지출 결의서 3개월치) ---------------- */

  var SAMPLE_FILES = [
    {
      name: '예시-1월-지출.csv',
      csv: '이름,부서,금액\n홍길동,가나팀,120000\n김가나,다라팀,98000\n'
    },
    {
      name: '예시-2월-지출.csv',
      csv: '부서,이름,금액\n다라팀,박다라,150000\n가나팀,홍길동,125000\n'
    },
    {
      name: '예시-3월-지출.csv',
      csv: '이름,금액,비고\n김가나,99000,추가 지급\n홍길동,130000,\n'
    }
  ];

  var SAMPLE_SHEETS = [
    { name: '1월', rows: [['이름', '부서', '금액'], ['홍길동', '가나팀', '120000'], ['김가나', '다라팀', '98000']] },
    { name: '2월', rows: [['이름', '부서', '금액'], ['박다라', '다라팀', '150000'], ['홍길동', '가나팀', '125000']] },
    { name: '3월', rows: [['이름', '부서', '금액'], ['김가나', '다라팀', '99000']] }
  ];

  var api = {
    MAX_FILES: MAX_FILES,
    MAX_FILE_BYTES: MAX_FILE_BYTES,
    MAX_TOTAL_ROWS: MAX_TOTAL_ROWS,
    MAX_SHEETS: MAX_SHEETS,
    PREVIEW_ROWS: PREVIEW_ROWS,
    SOURCE_COLUMN: SOURCE_COLUMN,
    SAMPLE_FILES: SAMPLE_FILES,
    SAMPLE_SHEETS: SAMPLE_SHEETS,
    isBlankRow: isBlankRow,
    widthOf: widthOf,
    uniqueLabels: uniqueLabels,
    tableCols: tableCols,
    mergeTables: mergeTables,
    toOutputRows: toOutputRows,
    cleanFileNamePart: cleanFileNamePart,
    sheetCsvNames: sheetCsvNames,
    crc32: crc32,
    makeZip: makeZip
  };

  root.MergeCore = api;
})(typeof window !== 'undefined' ? window : this);
