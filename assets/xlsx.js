/* ==========================================================================
   오피스 문서 에이전트 · xlsx.js
   시트 모델 → 편집 가능한 Excel(.xlsx)
   · 머리행 고정, 자동 필터, 열 너비, 숫자 서식(천 단위·%·날짜)
   · 합계·비율은 셀 참조 수식(=SUM, =D4/E4) + 계산 결과 캐시 + fullCalcOnLoad
   · 차트는 워크시트 셀 범위를 참조하는 네이티브 차트(xl/charts/chartN.xml)
   ========================================================================== */
(function (global) {
  'use strict';
  var O = global.OOXML;
  var Charts = global.OOXMLCharts;
  var esc = O.esc;
  var SS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  var R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  var A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';

  var INK = '1A1A1A', ACCENT = '123B6D', LINE = 'E3E6EA';

  var S = {
    title: 1, note: 2, header: 3,
    text: 4, num: 5, money: 6, pct: 7, date: 8,
    zText: 9, zNum: 10, zMoney: 11, zPct: 12, zDate: 13,
    tText: 14, tNum: 15, tMoney: 16, tPct: 17,
    label: 18, summary: 19, summaryLabel: 20
  };

  function isNumType(t) { return t === 'num' || t === 'money' || t === 'pct'; }

  function dateSerial(v) {
    if (v === null || v === undefined || v === '') return null;
    var s = String(v).trim().replace(/년\s*/g, '-').replace(/월\s*/g, '-').replace(/일/g, '').replace(/\./g, '-');
    var d = new Date(s);
    if (isNaN(d.getTime())) return null;
    return Math.round((d.getTime() - Date.UTC(1899, 11, 30)) / 86400000);
  }

  function cellXml(ref, value, style, opts) {
    opts = opts || {};
    var s = style ? ' s="' + style + '"' : '';
    if (opts.formula) {
      var cached = opts.cached;
      var cachedXml = (cached === undefined || cached === null || !isFinite(cached)) ? '' : '<v>' + Math.round(cached * 100000) / 100000 + '</v>';
      return '<c r="' + ref + '"' + s + '><f>' + esc(opts.formula) + '</f>' + cachedXml + '</c>';
    }
    if (typeof value === 'number' && isFinite(value)) return '<c r="' + ref + '"' + s + '><v>' + value + '</v></c>';
    var text = value === null || value === undefined ? '' : String(value);
    if (text === '') return '<c r="' + ref + '"' + s + '/>';
    return '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + esc(text) + '</t></is></c>';
  }

  function colIndex(letter) {
    var n = 0;
    for (var i = 0; i < letter.length; i++) n = n * 26 + (letter.charCodeAt(i) - 64);
    return n - 1;
  }

  function colWidthFor(col, rows) {
    var w = O.textWidthEm(col.label || '') + 3;
    rows.slice(0, 60).forEach(function (r) {
      var v = r[col._i];
      if (v !== undefined && v !== null && v !== '') {
        var text = typeof v === 'number' ? O.fmtNumber(v, 1) : String(v);
        w = Math.max(w, O.textWidthEm(text) + 3);
      }
    });
    return O.clamp(Math.round(w * 1.15), 9, 38);
  }

  function safeSheetName(n, used) {
    var name = String(n || 'Sheet').replace(/[\\\/\?\*\[\]:]/g, ' ‘').replace(/\s+/g, ' ').trim().slice(0, 24) || 'Sheet';
    var base = name, i = 2;
    while (used[name]) { name = (base + ' ' + i).slice(0, 26); i++; }
    used[name] = true;
    return name;
  }

  function buildSheet(sheet, index, usedNames) {
    var columns = (sheet.columns || []).filter(function (c) { return c && c.label !== undefined; });
    var rows = (sheet.rows || []).filter(function (r) { return Array.isArray(r) && r.length; }).slice(0, 400);
    if (!columns.length) return null;
    columns.forEach(function (c, i) { c._i = i; });

    var name = safeSheetName(sheet.name || ('Sheet' + index), usedNames);
    var nCols = columns.length;
    var lastCol = O.colRef(nCols - 1);
    var hasTitle = !!sheet.title;
    var hasNote = !!sheet.note;
    var headerRow = 1 + (hasTitle ? 1 : 0) + (hasNote ? 1 : 0);
    var firstData = headerRow + 1;
    var dataCount = rows.length;
    var lastData = firstData + Math.max(1, dataCount) - 1;
    var totalRowIdx = (sheet.totalRow && dataCount > 1) ? firstData + dataCount : 0;
    var merges = [];
    var rowsXml = [];

    if (hasTitle) {
      rowsXml.push('<row r="1" ht="32" customHeight="1">' + cellXml('A1', sheet.title, S.title) + '</row>');
      if (nCols > 1) merges.push('A1:' + lastCol + '1');
    }
    if (hasNote) {
      var nr = hasTitle ? 2 : 1;
      rowsXml.push('<row r="' + nr + '" ht="20" customHeight="1">' + cellXml('A' + nr, sheet.note, S.note) + '</row>');
      if (nCols > 1) merges.push('A' + nr + ':' + lastCol + nr);
    }

    rowsXml.push('<row r="' + headerRow + '" ht="27" customHeight="1">' +
      columns.map(function (c, i) { return cellXml(O.colRef(i) + headerRow, c.label || '', S.header); }).join('') + '</row>');

    var caches = {};
    rows.forEach(function (row, ri) {
      var r = firstData + ri;
      var cells = columns.map(function (c, ci) {
        var ref = O.colRef(ci) + r;
        var type = c.type || 'text';
        var raw = row[ci];
        var zebra = ri % 2 === 1;
        var base = isNumType(type)
          ? (zebra ? { num: S.zNum, money: S.zMoney, pct: S.zPct }[type] : { num: S.num, money: S.money, pct: S.pct }[type])
          : (type === 'date' ? (zebra ? S.zDate : S.date) : (zebra ? S.zText : S.text));

        if (type === 'pct') {
          if (c.formula && c.formula.num && c.formula.den) {
            var ni = colIndex(c.formula.num), di = colIndex(c.formula.den);
            var nv = O.toNumber(row[ni]), dv = O.toNumber(row[di]);
            var cached = (nv !== null && dv) ? nv / dv : null;
            if (cached !== null && isFinite(cached)) caches[ref] = cached;
            return cellXml(ref, null, base, { formula: c.formula.num + r + '/' + c.formula.den + r, cached: cached });
          }
          var p = O.toNumber(raw);
          if (p === null) return cellXml(ref, raw, base);
          var pv = Math.abs(p) >= 1 ? p / 100 : p;
          caches[ref] = pv;
          return cellXml(ref, pv, base);
        }
        if (type === 'money' || type === 'num') {
          if (c.formula && c.formula.num && c.formula.den && c.formula.op === 'mul') {
            var ni2 = colIndex(c.formula.num), di2 = colIndex(c.formula.den);
            var nv2 = O.toNumber(row[ni2]), dv2 = O.toNumber(row[di2]);
            var calc = (nv2 !== null && dv2 !== null) ? nv2 * dv2 : null;
            if (calc !== null && isFinite(calc)) caches[ref] = calc;
            return cellXml(ref, null, base, { formula: c.formula.num + r + '*' + c.formula.den + r, cached: calc });
          }
          var n = O.toNumber(raw);
          if (n === null) return cellXml(ref, raw, base);
          caches[ref] = n;
          return cellXml(ref, n, base);
        }
        if (type === 'date') {
          var serial = dateSerial(raw);
          if (serial === null) return cellXml(ref, raw, base);
          return cellXml(ref, serial, base);
        }
        return cellXml(ref, raw, base);
      }).join('');
      rowsXml.push('<row r="' + r + '">' + cells + '</row>');
    });

    if (totalRowIdx) {
      var cells2 = columns.map(function (c, ci) {
        var ref = O.colRef(ci) + totalRowIdx;
        var type = c.type || 'text';
        var range = O.colRef(ci) + firstData + ':' + O.colRef(ci) + (firstData + dataCount - 1);
        if (ci === 0) return cellXml(ref, sheet.totalLabel || '합계', S.tText);
        if (type === 'text' || type === 'date') return cellXml(ref, '', S.tText);
        var total = 0;
        for (var r2 = firstData; r2 < firstData + dataCount; r2++) {
          var key = O.colRef(ci) + r2;
          if (caches[key] !== undefined) total += caches[key];
        }
        var style = type === 'money' ? S.tMoney : (type === 'pct' ? S.tPct : S.tNum);
        return cellXml(ref, null, style, { formula: 'SUM(' + range + ')', cached: total });
      }).join('');
      rowsXml.push('<row r="' + totalRowIdx + '" ht="25" customHeight="1">' + cells2 + '</row>');
    }

    var colsXml = '<cols>' + columns.map(function (c, i) {
      return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + (c.width || colWidthFor(c, rows)) + '" customWidth="1"/>';
    }).join('') + '</cols>';

    var lastRow = totalRowIdx || Math.max(headerRow, lastData);
    var filterRef = 'A' + headerRow + ':' + lastCol + (totalRowIdx ? totalRowIdx - 1 : lastRow);

    var chartSpec = sheet.chart ? makeChartSpec(sheet, columns, rows, firstData, lastData, name) : null;

    var xml = O.xmlHeader() +
      '<worksheet xmlns="' + SS + '" xmlns:r="' + R_NS + '">' +
      '<sheetPr><tabColor rgb="FF' + ACCENT + '"/></sheetPr>' +
      '<dimension ref="A1:' + lastCol + lastRow + '"/>' +
      '<sheetViews><sheetView ' + (index === 1 ? 'tabSelected="1" ' : '') + 'workbookViewId="0">' +
      '<pane ySplit="' + headerRow + '" topLeftCell="A' + (headerRow + 1) + '" activePane="bottomLeft" state="frozen"/>' +
      '<selection pane="bottomLeft" activeCell="A' + (headerRow + 1) + '" sqref="A' + (headerRow + 1) + '"/></sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="18"/>' + colsXml +
      '<sheetData>' + rowsXml.join('') + '</sheetData>' +
      (merges.length ? '<mergeCells count="' + merges.length + '">' + merges.map(function (m) { return '<mergeCell ref="' + m + '"/>'; }).join('') + '</mergeCells>' : '') +
      '<autoFilter ref="' + filterRef + '"/>' +
      (chartSpec ? '<drawing r:id="rIdDraw1"/>' : '') +
      '<pageMargins left="0.5" right="0.5" top="0.6" bottom="0.6" header="0.3" footer="0.3"/>' +
      '<pageSetup paperSize="9" orientation="' + (nCols > 5 ? 'landscape' : 'portrait') + '" fitToWidth="1" fitToHeight="0"/>' +
      '</worksheet>';

    return { name: name, xml: xml, chart: chartSpec, headerRow: headerRow, lastRow: lastRow, nCols: nCols };
  }

  function makeChartSpec(sheet, columns, rows, firstData, lastData, name) {
    var valueCols = [];
    columns.forEach(function (c, i) {
      if (i === 0) return;
      if (isNumType(c.type)) valueCols.push(i);
    });
    if (!valueCols.length || !rows.length) return null;
    var q = "'" + name.replace(/'/g, "''") + "'!";
    var catRef = q + '$A$' + firstData + ':$A$' + (firstData + rows.length - 1);
    var series = valueCols.slice(0, 4).map(function (ci) {
      return {
        name: columns[ci].label,
        values: rows.map(function (r) { return O.toNumber(r[ci]) || 0; }),
        refs: {
          cat: catRef,
          val: q + '$' + O.colRef(ci) + '$' + firstData + ':$' + O.colRef(ci) + '$' + (firstData + rows.length - 1),
          name: q + '$' + O.colRef(ci) + '$' + (firstData - 1)
        }
      };
    });
    return {
      type: (sheet.chart && sheet.chart.type) || 'column',
      categories: rows.map(function (r) { return String(r[0] === undefined ? '' : r[0]); }),
      series: series,
      title: (sheet.chart && sheet.chart.title) || sheet.title || sheet.name,
      fmt: columns[valueCols[0]].type === 'pct' ? '0.0%' : '#,##0',
      anchor: { col: columns.length + 1, row: 2 }
    };
  }

  function drawingXml(chart, n) {
    var from = chart.anchor || { col: 6, row: 2 };
    var w = 9, h = 18;
    return O.xmlHeader() +
      '<xdr:wsDr xmlns:xdr="' + XDR + '" xmlns:a="' + A_NS + '">' +
      '<xdr:twoCellAnchor editAs="oneCell">' +
      '<xdr:from><xdr:col>' + from.col + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + from.row + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:to><xdr:col>' + (from.col + w) + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + (from.row + h) + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
      '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + (100 + n) + '" name="차트 ' + n + '"/>' +
      '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="' + R_NS + '" r:id="rId1"/>' +
      '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>';
  }

  /* ------------------------------------------------------------- styles.xml */
  function stylesXml() {
    var fonts = [
      '<font><sz val="9.5"/><color rgb="FF2B3440"/><name val="맑은 고딕"/><charset val="129"/></font>',
      '<font><b/><sz val="10"/><color rgb="FF1A1A1A"/><name val="맑은 고딕"/><charset val="129"/></font>',
      '<font><b/><sz val="15"/><color rgb="FF23303F"/><name val="맑은 고딕"/><charset val="129"/></font>',
      '<font><sz val="8.5"/><color rgb="FF6B7480"/><name val="맑은 고딕"/><charset val="129"/></font>',
      '<font><b/><sz val="9.5"/><color rgb="FF23303F"/><name val="맑은 고딕"/><charset val="129"/></font>'
    ];
    var fills = [
      '<fill><patternFill patternType="none"/></fill>',
      '<fill><patternFill patternType="gray125"/></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFEDF1F7"/><bgColor indexed="64"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF7F9FB"/><bgColor indexed="64"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFEFF3F8"/><bgColor indexed="64"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF3F6FA"/><bgColor indexed="64"/></patternFill></fill>'
    ];
    var borders = [
      '<border><left/><right/><top/><bottom/><diagonal/></border>',
      '<border><left/><right/><top/><bottom style="thin"><color rgb="FF' + LINE + '"/></bottom><diagonal/></border>',
      '<border><left/><right/><top style="medium"><color rgb="FF1F4E79"/></top><bottom style="thin"><color rgb="FF' + LINE + '"/></bottom><diagonal/></border>'
    ];

    function xf(font, fill, border, numFmt, align) {
      return '<xf numFmtId="' + (numFmt || 0) + '" fontId="' + font + '" fillId="' + fill + '" borderId="' + border + '" xfId="0"' +
        ' applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment ' + (align || 'vertical="center"') + '/></xf>';
    }

    var cellXfs = [
      xf(0, 0, 0, 0, 'vertical="center"'),
      xf(2, 0, 0, 0, 'vertical="center"'),
      xf(3, 0, 0, 0, 'vertical="center"'),
      xf(1, 2, 1, 0, 'horizontal="center" vertical="center" wrapText="1"'),
      xf(0, 0, 1, 0, 'horizontal="left" vertical="center" wrapText="1"'),
      xf(0, 0, 1, 166, 'horizontal="right" vertical="center"'),
      xf(0, 0, 1, 167, 'horizontal="right" vertical="center"'),
      xf(0, 0, 1, 168, 'horizontal="right" vertical="center"'),
      xf(0, 0, 1, 169, 'horizontal="center" vertical="center"'),
      xf(0, 3, 1, 0, 'horizontal="left" vertical="center" wrapText="1"'),
      xf(0, 3, 1, 166, 'horizontal="right" vertical="center"'),
      xf(0, 3, 1, 167, 'horizontal="right" vertical="center"'),
      xf(0, 3, 1, 168, 'horizontal="right" vertical="center"'),
      xf(0, 3, 1, 169, 'horizontal="center" vertical="center"'),
      xf(4, 4, 2, 0, 'horizontal="left" vertical="center"'),
      xf(4, 4, 2, 166, 'horizontal="right" vertical="center"'),
      xf(4, 4, 2, 167, 'horizontal="right" vertical="center"'),
      xf(4, 4, 2, 168, 'horizontal="right" vertical="center"'),
      xf(4, 0, 1, 0, 'horizontal="left" vertical="center"'),
      xf(0, 5, 1, 0, 'horizontal="left" vertical="center" wrapText="1"'),
      xf(4, 5, 1, 0, 'horizontal="left" vertical="center"')
    ];

    return O.xmlHeader() +
      '<styleSheet xmlns="' + SS + '">' +
      '<numFmts count="4">' +
      '<numFmt numFmtId="166" formatCode="#,##0.##"/>' +
      '<numFmt numFmtId="167" formatCode="#,##0&quot;원&quot;"/>' +
      '<numFmt numFmtId="168" formatCode="0.0%"/>' +
      '<numFmt numFmtId="169" formatCode="yyyy-mm-dd"/>' +
      '</numFmts>' +
      '<fonts count="' + fonts.length + '">' + fonts.join('') + '</fonts>' +
      '<fills count="' + fills.length + '">' + fills.join('') + '</fills>' +
      '<borders count="' + borders.length + '">' + borders.join('') + '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="' + cellXfs.length + '">' + cellXfs.join('') + '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>';
  }

  /* ------------------------------------------------------------- 부록 시트 */
  function appendixSheets(model) {
    var out = [];
    if ((model.summary || []).length) {
      out.push({
        name: '요약',
        title: model.meta.title,
        note: '요약 · ' + (model.meta.date || O.todayLabel()) + (model.sources.length ? ' · 출처 ' + model.sources.length + '건' : ''),
        columns: [{ label: '구분', type: 'text', width: 14 }, { label: '내용', type: 'text', width: 96 }],
        rows: model.summary.map(function (s, i) { return ['요약 ' + (i + 1), s]; }),
        totalRow: false
      });
    }
    var claims = model.claims || [];
    if (claims.length) {
      var label = { verified: '확인', single: '단일 출처', conflict: '불일치', unverified: '미확인' };
      out.push({
        name: '검증',
        title: '데이터 검증 내역',
        note: '검증 1패스 · ' + (model.verification ? DocLine(model.verification) : '') + ' · 백분율 표시 없음(건수)',
        columns: [
          { label: '번호', type: 'num', width: 7 },
          { label: '주장', type: 'text', width: 70 },
          { label: '판정', type: 'text', width: 12 },
          { label: '출처', type: 'text', width: 12 },
          { label: '비고', type: 'text', width: 40 }
        ],
        rows: claims.map(function (c) {
          return [c.id, c.text, label[c.status] || c.status, (c.sources || []).map(function (n) { return '[' + n + ']'; }).join(' '), c.note || ''];
        }),
        totalRow: false
      });
    }
    if ((model.sources || []).length) {
      out.push({
        name: '출처',
        title: '참고 자료',
        note: '수집 시각 ' + ((model.research && model.research.collectedAt) || O.todayLabel()) + ' · 검색어 ' + (((model.research && model.research.queries) || []).length) + '건',
        columns: [
          { label: '번호', type: 'num', width: 7 },
          { label: '제목', type: 'text', width: 56 },
          { label: '도메인', type: 'text', width: 22 },
          { label: 'URL', type: 'text', width: 64 },
          { label: '조회일', type: 'text', width: 13 }
        ],
        rows: model.sources.map(function (s) { return [s.n, s.title, s.domain, s.url, s.date]; }),
        totalRow: false
      });
    }
    return out;
  }

  function DocLine(v) {
    if (!v || !v.summary) return '';
    var s = v.summary;
    return '확인 ' + s.verified + ' · 단일 출처 ' + s.single + ' · 불일치 ' + s.conflict + ' · 미확인 ' + s.unverified;
  }

  /* ------------------------------------------------------------- 워크북 조립 */
  function planSheets(model) {
    var meta = model.meta || {};
    var sheets = (model.sheets && model.sheets.length) ? model.sheets.slice() : DocModelDerive(model);
    if (!sheets.length) {
      sheets = [{
        name: '문서', title: meta.title || '문서',
        columns: [{ label: '항목', type: 'text' }, { label: '내용', type: 'text' }],
        rows: [['내용', '']]
      }];
    }
    var appendix = appendixSheets(model);
    var summarySheet = appendix.filter(function (s) { return s.name === '요약'; });
    var tailSheets = appendix.filter(function (s) { return s.name !== '요약'; });
    return summarySheet.concat(sheets).concat(tailSheets);
  }

  function build(model) {
    var meta = model.meta || {};
    var sheets = planSheets(model);

    var used = {};
    var built = [];
    sheets.forEach(function (s, i) {
      var r = buildSheet(s, i + 1, used);
      if (r) built.push(r);
    });
    if (!built.length) return null;

    var chartFiles = [];
    built.forEach(function (b, i) {
      if (!b.chart) return;
      chartFiles.push({ sheetIndex: i + 1, spec: b.chart, number: chartFiles.length + 1 });
    });

    var ct = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
      '<Default Extension="xml" ContentType="application/xml"/>',
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'];

    built.forEach(function (b, i) {
      ct.push('<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
      if (b.chart) {
        ct.push('<Override PartName="/xl/worksheets/_rels/sheet' + (i + 1) + '.xml.rels" ContentType="application/vnd.openxmlformats-package.relationships+xml" Ignorable=""/>');
      }
    });
    chartFiles.forEach(function (c) {
      ct.push('<Override PartName="/xl/charts/chart' + c.number + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>');
      ct.push('<Override PartName="/xl/drawings/drawing' + c.number + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>');
    });

    var files = [];
    files.push({
      name: '[Content_Types].xml',
      data: O.xmlHeader() + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        ct.filter(function (s) { return s.indexOf('Ignorable') < 0; }).join('') + '</Types>'
    });
    files.push({
      name: '_rels/.rels',
      data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>'
    });
    files.push({ name: 'docProps/core.xml', data: coreXml(meta) });
    files.push({ name: 'docProps/app.xml', data: appXml(built.length) });

    var wbSheets = built.map(function (b, i) {
      return '<sheet name="' + esc(b.name) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>';
    }).join('');
    files.push({
      name: 'xl/workbook.xml',
      data: O.xmlHeader() + '<workbook xmlns="' + SS + '" xmlns:r="' + R_NS + '">' +
        '<workbookPr/><bookViews><workbookView activeTab="0"/></bookViews>' +
        '<sheets>' + wbSheets + '</sheets>' +
        '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'
    });

    var wbRels = built.map(function (b, i) {
      return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>';
    }).join('');
    wbRels += '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';
    files.push({
      name: 'xl/_rels/workbook.xml.rels',
      data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + wbRels + '</Relationships>'
    });
    files.push({ name: 'xl/styles.xml', data: stylesXml() });

    built.forEach(function (b, i) {
      files.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: b.xml });
    });

    chartFiles.forEach(function (c) {
      var n = c.number;
      var sheetIdx = c.sheetIndex;
      var xml = Charts.chartXml(c.spec, { embedded: false });
      if (!xml) return;
      files.push({ name: 'xl/charts/chart' + n + '.xml', data: xml });
      files.push({ name: 'xl/drawings/drawing' + n + '.xml', data: drawingXml(c.spec, n) });
      files.push({
        name: 'xl/drawings/_rels/drawing' + n + '.xml.rels',
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + n + '.xml"/>' +
          '</Relationships>'
      });
      files.push({
        name: 'xl/worksheets/_rels/sheet' + sheetIdx + '.xml.rels',
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rIdDraw1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing' + n + '.xml"/>' +
          '</Relationships>'
      });
    });

    return O.zip(files);
  }

  function DocModelDerive(model) {
    if (global.DocModel && global.DocModel.deriveSheets) return global.DocModel.deriveSheets(model);
    return [];
  }

  function coreXml(meta) {
    return O.xmlHeader() +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(meta.title || '') + '</dc:title><dc:creator>' + esc(meta.author || meta.org || '오피스 문서 에이전트') + '</dc:creator>' +
      '<cp:lastModifiedBy>' + esc(meta.author || '오피스 문서 에이전트') + '</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + new Date().toISOString().replace(/\.\d+Z$/, 'Z') + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + new Date().toISOString().replace(/\.\d+Z$/, 'Z') + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  function appXml(n) {
    return O.xmlHeader() +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>오피스 문서 에이전트</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
      '<HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>워크시트</vt:lpstr></vt:variant>' +
      '<vt:variant><vt:i4>' + n + '</vt:i4></vt:variant></vt:vector></HeadingPairs>' +
      '<TitlesOfParts><vt:vector size="' + n + '" baseType="lpstr">' + Array(n).fill('<vt:lpstr>Sheet</vt:lpstr>').join('') + '</vt:vector></TitlesOfParts>' +
      '<Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>' +
      '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>';
  }

  global.OOXMLXlsx = { build: build, plan: planSheets, stylesXml: stylesXml };
})(typeof window !== 'undefined' ? window : globalThis);
