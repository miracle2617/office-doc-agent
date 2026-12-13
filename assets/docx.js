/* ==========================================================================
   오피스 문서 에이전트 · docx.js
   문서 모델 → 편집 가능한 Word(.docx)
   · 표지 → 요약 → 본문(문단·불릿·네이티브 표) → 네이티브 차트(c:chart)
   · 모든 글자는 문단/런, 표는 w:tbl 개체. 이미지로 굽지 않는다.
   ========================================================================== */
(function (global) {
  'use strict';
  var O = global.OOXML;
  var Charts = global.OOXMLCharts;
  var esc = O.esc;

  var T = (global.DesignTokens || { color: {}, docx: {} });
  var C = T.color, DX = T.docx;
  var CM = 567;                   /* 1cm = 567 twips */
  var PAGE_W = DX.pageW || 11906, PAGE_H = DX.pageH || 16838;  /* A4 */
  var MARGIN_V = DX.marginV || 1417;   /* 상하 25mm */
  var MARGIN_H = DX.marginH || 1247;   /* 좌우 22mm */
  var CONTENT_W = PAGE_W - MARGIN_H * 2;

  var INK = C.ink || '1A1A1A', MUTED = C.muted || '5B6470', LINE = C.line || 'E3E6EA';
  var ACCENT = C.accent || '123B6D', SOFT = C.accentSoft || 'EDF1F7';
  var BODY = C.body || '2B3038', ZEBRA = C.zebra || 'F7F8FA';
  var BODY_PT = DX.body || 10.5, CAPTION_PT = DX.caption || 9;

  function rich(text, o) {
    o = o || {};
    /* **굵게** 만 지원 — 그 밖의 마크다운 기호는 normalize 단계에서 제거된다. */
    var parts = String(text === null || text === undefined ? '' : text).split(/(\*\*[^*]+\*\*)/g);
    return parts.filter(function (p) { return p !== ''; }).map(function (p) {
      var bold = /^\*\*[^*]+\*\*$/.test(p);
      var text2 = bold ? p.slice(2, -2) : p;
      if (!text2) return '';
      return '<w:r><w:rPr>' + rPr({ b: o.b || bold, i: o.i, size: o.size || 9.8, color: o.color || INK, spacing: o.spacing, u: o.u }) + '</w:rPr>' +
        '<w:t xml:space="preserve">' + esc(text2) + '</w:t></w:r>';
    }).join('');
  }

  function rPr(o) {
    o = o || {};
    var sz = Math.round((o.size || 9.8) * 2);
    var s = '<w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/>';
    if (o.b) s += '<w:b/><w:bCs/>';
    if (o.i) s += '<w:i/><w:iCs/>';
    if (o.color) s += '<w:color w:val="' + o.color + '"/>';
    if (o.spacing) s += '<w:spacing w:val="' + o.spacing + '"/>';
    s += '<w:sz w:val="' + sz + '"/><w:szCs w:val="' + sz + '"/>';
    if (o.u) s += '<w:u w:val="single"/>';
    s += '<w:lang w:val="ko-KR" w:eastAsia="ko-KR"/>';
    return s;
  }

  /* o: {align,before,after,line,ind,left,hanging,keepNext,pb,bdr,shd,numId,ilvl,outline,space} */
  function pPr(o) {
    o = o || {};
    var s = '';
    if (o.pb) s += '<w:pageBreakBefore/>';
    if (o.keepNext) s += '<w:keepNext/><w:keepLines/>';
    if (o.numId) s += '<w:numPr><w:ilvl w:val="' + (o.ilvl || 0) + '"/><w:numId w:val="' + o.numId + '"/></w:numPr>';
    if (o.bdr) {
      s += '<w:pBdr>' + Object.keys(o.bdr).map(function (side) {
        var b = o.bdr[side];
        return '<w:' + side + ' w:val="single" w:sz="' + (b.sz || 4) + '" w:space="' + (b.space === undefined ? 4 : b.space) + '" w:color="' + (b.color || LINE) + '"/>';
      }).join('') + '</w:pBdr>';
    }
    if (o.shd) s += '<w:shd w:val="clear" w:color="auto" w:fill="' + o.shd + '"/>';
    s += '<w:spacing w:before="' + (o.before === undefined ? 0 : o.before) + '" w:after="' + (o.after === undefined ? 100 : o.after) + '"' +
      ' w:line="' + (o.line || 288) + '" w:lineRule="auto"/>';
    if (o.ind || o.left || o.hanging) {
      s += '<w:ind' + (o.left ? ' w:left="' + o.left + '"' : '') + (o.hanging ? ' w:hanging="' + o.hanging + '"' : '') + '/>';
    }
    if (o.align) s += '<w:jc w:val="' + o.align + '"/>';
    if (o.outline !== undefined) s += '<w:outlineLvl w:val="' + o.outline + '"/>';
    return s;
  }

  function para(text, o) {
    o = o || {};
    return '<w:p><w:pPr>' + pPr(o) + '</w:pPr>' + (text === '' ? '' : rich(text, o)) + '</w:p>';
  }

  function spacer(pt) {
    return '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="' + Math.round((pt || 6) * 20) + '" w:lineRule="exact"/></w:pPr></w:p>';
  }

  function pageBreak() {
    return '<w:p><w:pPr><w:pageBreakBefore/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:p>';
  }

  function field(instr) {
    var rp = '<w:rPr><w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕"/><w:color w:val="' + MUTED + '"/><w:sz w:val="16"/></w:rPr>';
    return '<w:r>' + rp + '<w:fldChar w:fldCharType="begin"/></w:r>' +
      '<w:r>' + rp + '<w:instrText xml:space="preserve"> ' + instr + ' </w:instrText></w:r>' +
      '<w:r>' + rp + '<w:fldChar w:fldCharType="separate"/></w:r>' +
      '<w:r>' + rp + '<w:t>1</w:t></w:r>' +
      '<w:r>' + rp + '<w:fldChar w:fldCharType="end"/></w:r>';
  }

  /* ---------------------------------------------------------------- 표 */
  function borderXml(color, sz) {
    return '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(function (s) {
      return '<w:' + s + ' w:val="single" w:sz="' + (sz || 4) + '" w:space="0" w:color="' + (color || LINE) + '"/>';
    }).join('') + '</w:tblBorders>';
  }

  function cellMargins(t, b, l, r) {
    return '<w:tblCellMar><w:top w:w="' + (t === undefined ? 90 : t) + '" w:type="dxa"/>' +
      '<w:left w:w="' + (l === undefined ? 120 : l) + '" w:type="dxa"/>' +
      '<w:bottom w:w="' + (b === undefined ? 90 : b) + '" w:type="dxa"/>' +
      '<w:right w:w="' + (r === undefined ? 120 : r) + '" w:type="dxa"/></w:tblCellMar>';
  }

  function numberWidths(columns, rows, total) {
    var weights = columns.map(function (c, i) {
      var maxLen = O.textWidthEm(c.label || '');
      rows.forEach(function (r) {
        var v = r[i];
        if (v !== undefined && v !== null) maxLen = Math.max(maxLen, O.textWidthEm(v) * 0.9);
      });
      var kind = c.type || 'text';
      var w = O.clamp(maxLen, 6, 34);
      if (kind === 'num' || kind === 'money' || kind === 'pct') w = O.clamp(w, 6, 14);
      return w;
    });
    var sum = weights.reduce(function (a, b) { return a + b; }, 0) || 1;
    var widths = weights.map(function (w) { return Math.round((w / sum) * total); });
    /* 너무 좁은 열은 최소 2.0cm 보장 */
    var min = Math.round(2.0 * CM);
    widths = widths.map(function (w) { return Math.max(w, min); });
    var s2 = widths.reduce(function (a, b) { return a + b; }, 0);
    if (s2 !== total) widths = widths.map(function (w) { return Math.round((w / s2) * total); });
    return widths;
  }

  function tableXml(table, o) {
    o = o || {};
    var columns = table.columns || [];
    var rows = (table.rows || []).filter(function (r) { return Array.isArray(r) && r.length; });
    if (!columns.length || !rows.length) return '';
    var total = o.width || CONTENT_W;
    var widths = numberWidths(columns, rows, total);
    var hasTotal = !!table.totalRow;
    var headerRepeat = rows.length > 6;

    var grid = '<w:tblGrid>' + widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('') + '</w:tblGrid>';

    function cell(content, width, opt) {
      opt = opt || {};
      var shade = opt.shade ? '<w:shd w:val="clear" w:color="auto" w:fill="' + opt.shade + '"/>' : '';
      var borders = '';
      if (opt.topBorder) borders = '<w:tcBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="' + ACCENT + '"/></w:tcBorders>';
      else if (opt.header) borders = '<w:tcBorders><w:bottom w:val="single" w:sz="8" w:space="0" w:color="' + ACCENT + '"/></w:tcBorders>';
      return '<w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/>' + borders + shade +
        '<w:vAlign w:val="center"/></w:tcPr>' +
        '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="252" w:lineRule="auto"/>' +
        (opt.align ? '<w:jc w:val="' + opt.align + '"/>' : '') + '</w:pPr>' +
        rich(content === null || content === undefined ? '' : String(content), {
          b: opt.bold, size: opt.size || 9, color: opt.color || BODY
        }) + '</w:p></w:tc>';
    }

    var header = '<w:tr><w:trPr><w:tblHeader/></w:trPr>' +
      columns.map(function (c, i) {
        return cell(c.label || '', widths[i], { bold: true, color: INK, shade: SOFT, size: (DX.small ? DX.small - 0.5 : 8.5), topBorder: false, header: true });
      }).join('') + '</w:tr>';

    var body = rows.map(function (row, ri) {
      var isTotal = hasTotal && ri === rows.length - 1;
      var shade = isTotal ? 'EFF3F8' : (ri % 2 === 1 ? ZEBRA : null);
      return '<w:tr>' + columns.map(function (c, ci) {
        var kind = c.type || 'text';
        var align = (kind === 'num' || kind === 'money' || kind === 'pct') ? 'right' : 'left';
        var v = row[ci];
        if (kind === 'pct' && typeof v === 'number' && Math.abs(v) <= 1.5 && v !== 0) v = (v * 100).toFixed(1) + '%';
        else if ((kind === 'num' || kind === 'money') && typeof v === 'number') v = O.fmtNumber(v, 1);
        return cell(v, widths[ci], { align: align, bold: isTotal, shade: shade, size: (DX.small ? DX.small - 0.5 : 8.5), topBorder: isTotal });
      }).join('') + '</w:tr>';
    }).join('');

    return '<w:tbl><w:tblPr><w:tblW w:w="' + total + '" w:type="dxa"/><w:jc w:val="center"/>' +
      '<w:tblBorders>' +
      '<w:top w:val="single" w:sz="8" w:space="0" w:color="' + ACCENT + '"/>' +
      '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="' + ACCENT + '"/>' +
      '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="' + LINE + '"/>' +
      '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>' +
      '</w:tblBorders>' +
      '<w:tblLayout w:type="fixed"/>' + cellMargins(110, 110, 140, 140) + '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/>' +
      '</w:tblPr>' + grid + header + body + '</w:tbl>';
  }

  function boxXml(lines, o) {
    o = o || {};
    var width = o.width || CONTENT_W;
    var border = '<w:tcBorders>' +
      '<w:left w:val="single" w:sz="24" w:space="0" w:color="' + (o.borderColor || ACCENT) + '"/>' +
      '<w:top w:val="single" w:sz="2" w:space="0" w:color="' + (o.fill || SOFT) + '"/>' +
      '<w:bottom w:val="single" w:sz="2" w:space="0" w:color="' + (o.fill || SOFT) + '"/>' +
      '<w:right w:val="single" w:sz="2" w:space="0" w:color="' + (o.fill || SOFT) + '"/>' +
      '</w:tcBorders>';
    return '<w:tbl><w:tblPr><w:tblW w:w="' + width + '" w:type="dxa"/><w:jc w:val="center"/>' +
      '<w:tblBorders><w:top w:val="none" w:sz="0" w:color="auto"/><w:left w:val="none" w:sz="0" w:color="auto"/>' +
      '<w:bottom w:val="none" w:sz="0" w:color="auto"/><w:right w:val="none" w:sz="0" w:color="auto"/>' +
      '<w:insideH w:val="none" w:sz="0" w:color="auto"/><w:insideV w:val="none" w:sz="0" w:color="auto"/></w:tblBorders>' +
      '<w:tblLayout w:type="fixed"/>' +
      '<w:tblCellMar><w:top w:w="200" w:type="dxa"/><w:left w:w="260" w:type="dxa"/><w:bottom w:w="200" w:type="dxa"/><w:right w:w="240" w:type="dxa"/></w:tblCellMar>' +
      '</w:tblPr><w:tblGrid><w:gridCol w:w="' + width + '"/></w:tblGrid>' +
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="' + width + '" w:type="dxa"/>' + border +
      '<w:shd w:val="clear" w:color="auto" w:fill="' + (o.fill || SOFT) + '"/></w:tcPr>' +
      lines + '</w:tc></w:tr></w:tbl>';
  }

  /* ------------------------------------------------------- 문서 조립 */
  function build(model, opts) {
    opts = opts || {};
    var meta = model.meta || {};
    var sections = (model.sections || []).filter(function (s) { return s && (s.heading || s.bullets || s.paragraphs || s.table); });
    var title = clean(meta.title || '제목 없는 문서');
    var org = clean(meta.org || '');
    var dept = clean(meta.dept || '');
    var author = clean(meta.author || '');
    var dateLabel = meta.date || O.todayLabel(new Date());

    var chartParts = [];
    var R = [];
    var uid = 1;
    var tableNo = 0, chartNo = 0;

    /* ---- 표지 */
    var kicker = (meta.purposeLabel || '보고서').toUpperCase();
    R.push('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:pBdr><w:bottom w:val="single" w:sz="36" w:space="1" w:color="' + ACCENT + '"/></w:pBdr></w:pPr></w:p>');
    R.push(spacer(64));
    R.push(para(org + (dept ? '  ·  ' + dept : ''), { size: 8.6, color: MUTED, b: true, spacing: 30, after: 8 }));
    R.push(para(kicker, { size: 8, color: ACCENT, b: true, spacing: 60, after: 26 }));
    R.push(para(title, { size: 32, b: true, color: INK, after: 12, line: 280 }));
    if (meta.subtitle) R.push(para(meta.subtitle, { size: 12, color: MUTED, after: 22, line: 360 }));
    R.push('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr>' + rPr({ size: 1 }) + '</w:rPr><w:t> </w:t></w:r></w:p>');

    /* 표지 메타 정보 — 테두리 없는 2열 표 */
    var metaRows = [];
    if (author) metaRows.push(['작성', author]);
    if (meta.purposeLabel) metaRows.push(['문서 유형', meta.purposeLabel]);
    metaRows.push(['작성일', dateLabel]);
    if (meta.confidential) metaRows.push(['보안', meta.confidential]);
    R.push(boxXml(metaRows.map(function (row) {
      return '<w:p><w:pPr><w:spacing w:before="0" w:after="60" w:line="264" w:lineRule="auto"/></w:pPr>' +
        rich(row[0], { size: 8, color: MUTED, b: true }) + rich('    ' + row[1], { size: 8.6, color: INK }) + '</w:p>';
    }).join(''), { fill: 'FFFFFF', borderColor: 'FFFFFF' }));

    R.push(spacer(18));
    R.push(para('본 문서는 ' + org + ' 내부 검토·업무용으로 작성되었습니다. 수치는 작성 시점 기준입니다.', { size: 7.4, color: '8A939E', after: 0 }));

    /* ---- 목차 */
    if (sections.length > 1) {
      var tocEntries = sections.map(function (s, i) { return { n: i + 1, title: s.heading }; });
      if ((model.sources || []).length) tocEntries.push({ n: tocEntries.length + 1, title: '참고 자료' });
      if ((model.claims || []).length) tocEntries.push({ n: tocEntries.length + 1, title: '데이터 검증 내역' });
      R.push(pageBreak());
      R.push(para('CONTENTS', { size: 7.4, b: true, color: ACCENT, spacing: 50, after: 2 }));
      R.push(para('목차', { size: 18, b: true, color: INK, after: 4 }));
      R.push('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="' + ACCENT + '"/></w:pBdr></w:pPr></w:p>');
      R.push(spacer(8));
      tocEntries.forEach(function (e) {
        R.push('<w:p><w:pPr><w:spacing w:before="0" w:after="140" w:line="300" w:lineRule="auto"/><w:ind w:left="700" w:hanging="700"/></w:pPr>' +
          rich(String(e.n).padStart(2, '0'), { size: 10, b: true, color: ACCENT }) +
          rich('     ' + e.title, { size: 11, color: INK }) + '</w:p>');
      });
    }

    /* ---- 요약 */
    var summary = (model.summary || []).filter(function (s) { return s && String(s).trim(); });
    if (summary.length) {
      R.push(pageBreak());
      R.push(para('요약', { size: 10, b: true, color: ACCENT, spacing: 40, after: 6 }));
      R.push(para('SUMMARY', { size: 7, color: 'A3ADB8', spacing: 40, after: 12 }));
      var boxLines = summary.slice(0, 6).map(function (s) {
        return '<w:p><w:pPr><w:spacing w:before="0" w:after="90" w:line="300" w:lineRule="auto"/><w:ind w:left="280" w:hanging="200"/></w:pPr>' +
          rich('—  ', { size: 8.4, color: ACCENT, b: true }) + rich(s, { size: 9, color: BODY }) + '</w:p>';
      }).join('');
      R.push(boxXml(boxLines, { fill: SOFT }));
      R.push(spacer(10));
    }

    /* ---- 본문 */
    sections.forEach(function (sec, idx) {
      var num = (idx + 1 < 10 ? '0' : '') + (idx + 1);
      var first = idx === 0 && !summary.length;
      if (first) R.push(pageBreak());
      R.push(para(num + '  ·  ' + (meta.docCode || 'SECTION'), { size: 7.4, b: true, color: ACCENT, spacing: 40, before: idx === 0 ? 0 : 300, after: 2, keepNext: true }));
      R.push(para(sec.heading || '제목 없음', { size: 18, b: true, color: INK, after: 10, line: 300, keepNext: true, bdr: { bottom: { sz: 6, color: 'E3E7EC', space: 6 } } }));
      if (sec.lead) R.push(para(sec.lead, { size: 10.5, color: MUTED, after: 12, line: 330, keepNext: true }));

      (sec.paragraphs || []).forEach(function (p) {
        R.push(para(p, { size: BODY_PT, color: BODY, after: 120, line: 330 }));
      });

      var bullets = (sec.bullets || []).filter(function (b) { return b && String(b).trim(); });
      if (bullets.length) {
        bullets.forEach(function (b) {
          R.push(para(b, { size: BODY_PT, color: BODY, after: 80, line: 320, numId: 1, left: 360, hanging: 240 }));
        });
      }

      if (sec.table && (sec.table.columns || []).length) {
        tableNo++;
        var cap = sec.table.caption || sec.heading || '';
        R.push(para('표 ' + tableNo + '.  ' + cap, { size: 8, b: true, color: ACCENT, before: 140, after: 5, keepNext: true }));
        R.push(tableXml(sec.table));
        /* 표 아래 여백 */
        R.push(spacer(4));
        if (sec.table.chart) {
          var parts = Charts.chartParts(chartSpec(sec), 'word', uid++, {});
          if (parts) {
            chartParts.push(parts);
            chartNo++;
            R.push(para('그림 ' + chartNo + '.  ' + (sec.table.chart.title || cap) + '  (원본 수치: 표 ' + tableNo + ')', { size: 8, b: true, color: ACCENT, before: 140, after: 6, keepNext: true }));
            R.push(chartDrawing('rIdChart' + parts.index, 15.6, 8.2, 'Chart ' + parts.index));
            R.push(para('차트는 오른쪽 클릭 → 차트 데이터 편집으로 표의 수치를 직접 고칠 수 있습니다.', { size: 7, color: '8A939E', after: 10 }));
          }
        }
      }

      if (sec.note) {
        R.push(spacer(6));
        R.push(boxXml('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="288" w:lineRule="auto"/></w:pPr>' +
          rich('※  ', { size: 8.4, color: ACCENT, b: true }) + rich(sec.note, { size: 8.4, color: MUTED }) + '</w:p>', { fill: 'F7F7F3', borderColor: '9AA6B4' }));
      }
    });

    /* ---- 부록: 참고 자료 */
    var sources = model.sources || [];
    if (sources.length) {
      R.push(pageBreak());
      R.push(para('APPENDIX', { size: 7.4, b: true, color: ACCENT, spacing: 50, after: 2 }));
      R.push(para('참고 자료', { size: 16, b: true, color: INK, after: 6, bdr: { bottom: { sz: 6, color: 'E3E7EC', space: 6 } } }));
      R.push(para('웹에서 공개된 자료를 검색해 반영했습니다. 조회 ' + ((model.research && model.research.collectedAt) || dateLabel) +
        ' · 검색어 ' + (((model.research && model.research.queries) || []).length) + '건 · 출처 ' + sources.length + '건', { size: 8, color: MUTED, after: 10 }));
      sources.forEach(function (s) {
        R.push('<w:p><w:pPr><w:spacing w:before="0" w:after="70" w:line="276" w:lineRule="auto"/><w:ind w:left="560" w:hanging="560"/></w:pPr>' +
          rich('[' + s.n + ']', { size: 8.4, b: true, color: ACCENT }) +
          rich('  ' + s.title, { size: 8.8, color: BODY }) + '</w:p>');
        R.push('<w:p><w:pPr><w:spacing w:before="0" w:after="110" w:line="240" w:lineRule="auto"/><w:ind w:left="560"/></w:pPr>' +
          rich((s.domain || '') + ' · ' + (s.date || '') + ' · ' + s.url, { size: 7.4, color: MUTED }) + '</w:p>');
      });
    }

    /* ---- 부록: 데이터 검증 */
    if ((model.claims || []).length) {
      R.push(pageBreak());
      R.push(para('APPENDIX', { size: 7.4, b: true, color: ACCENT, spacing: 50, after: 2 }));
      R.push(para('데이터 검증 내역', { size: 16, b: true, color: INK, after: 6, bdr: { bottom: { sz: 6, color: 'E3E7EC', space: 6 } } }));
      var vs = (model.verification && model.verification.summary) || {};
      R.push(para('확인 ' + (vs.verified || 0) + '건 · 단일 출처 ' + (vs.single || 0) + '건 · 불일치 ' + (vs.conflict || 0) + '건 · 미확인 ' + (vs.unverified || 0) + '건', { size: 8.4, b: true, color: BODY, after: 8 }));
      var label = { verified: '확인', single: '단일 출처', conflict: '불일치', unverified: '미확인' };
      var vrows = model.claims.map(function (c) {
        return [String(c.id), c.text, label[c.status] || c.status, (c.sources || []).map(function (n) { return '[' + n + ']'; }).join(' '), c.note || ''];
      });
      R.push(tableXml({
        columns: [{ label: '번호', type: 'text' }, { label: '주장', type: 'text' }, { label: '판정', type: 'text' }, { label: '출처', type: 'text' }, { label: '비고', type: 'text' }],
        rows: vrows, totalRow: false
      }));
      R.push(spacer(6));
      R.push(para('검증은 자동 1패스로 수행되었으며 100% 보장이 아닙니다. 불일치·미확인 항목은 본문에서 값을 병기하거나 추정으로 표시했습니다.', { size: 7.6, color: MUTED, after: 0 }));
    }

    /* ---- 부록: 첨부 이미지 */
    var images = (model.images || []);
    if (images.length) {
      R.push(pageBreak());
      R.push(para('APPENDIX', { size: 7.4, b: true, color: ACCENT, spacing: 50, after: 2 }));
      R.push(para('첨부 이미지', { size: 16, b: true, color: INK, after: 10 }));
      images.forEach(function (img, i) {
        R.push(para('첨부 ' + (i + 1) + '   ' + img.name, { size: 8.4, b: true, color: ACCENT, before: 140, after: 4 }));
        R.push(imageRun('rIdImg' + (i + 1), 15.0, img));
      });
    }

    /* ---- 맺음 */
    R.push(spacer(24));
    R.push('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:pBdr><w:top w:val="single" w:sz="4" w:space="6" w:color="' + LINE + '"/></w:pBdr><w:jc w:val="right"/></w:pPr>' +
      rich(org + (dept ? ' ' + dept : '') + '   ·   ' + dateLabel, { size: 7.6, color: '8A939E' }) + '</w:p>');

    var body = R.join('');

    var sectPr = '<w:sectPr>' +
      '<w:headerReference w:type="default" r:id="rIdHeader"/>' +
      '<w:footerReference w:type="default" r:id="rIdFooter"/>' +
      '<w:pgSz w:w="' + PAGE_W + '" w:h="' + PAGE_H + '"/>' +
      '<w:pgMar w:top="' + MARGIN_V + '" w:right="' + MARGIN_H + '" w:bottom="' + MARGIN_V + '" w:left="' + MARGIN_H + '" w:header="680" w:footer="680" w:gutter="0"/>' +
      '<w:titlePg/>' +
      '<w:docGrid w:linePitch="312"/></w:sectPr>';

    var documentXml = O.xmlHeader() +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
      'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
      '<w:body>' + body + sectPr + '</w:body></w:document>';

    return buildPackage(model, {
      documentXml: documentXml,
      charts: chartParts,
      images: model.images || [],
      header: headerXml(title, org),
      footer: footerXml(org, title),
      meta: meta,
      title: title
    });
  }

  function chartSpec(sec) {
    var t = sec.table || {};
    var chart = t.chart || {};
    var columns = t.columns || [];
    var rows = (t.rows || []).filter(function (r) { return Array.isArray(r); });
    if (rows.length && t.totalRow) rows = rows.slice(0, -1);   /* 합계행은 차트에서 제외 */
    var catIdx = 0;
    var valueCols = [];
    columns.forEach(function (c, i) {
      if (i === 0) return;
      if (c.type === 'num' || c.type === 'money' || c.type === 'pct' || c.type === 'date') valueCols.push(i);
    });
    if (!valueCols.length) valueCols = columns.map(function (_, i) { return i; }).slice(1, 3);
    var categories = rows.map(function (r) { return String(r[catIdx] === undefined ? '' : r[catIdx]); });
    var series = valueCols.slice(0, 4).map(function (ci) {
      return {
        name: columns[ci].label || ('계열 ' + (ci + 1)),
        values: rows.map(function (r) { return O.toNumber(r[ci]) || 0; })
      };
    });
    return {
      type: chart.type || 'column',
      categories: categories,
      series: series,
      title: chart.title || t.caption || sec.heading,
      fmt: columns[valueCols[0]] && columns[valueCols[0]].type === 'pct' ? '0.0"%"' : '#,##0'
    };
  }

  function imageRun(rid, wCm, img) {
    var cx = Math.round(wCm * 360000);
    var ratio = (img && img.w && img.h) ? img.h / img.w : 0.62;
    var cy = Math.min(Math.round(cx * ratio), Math.round(20 * 360000));
    var id = 700 + (Math.floor(Math.random() * 90));
    return '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="80" w:after="120" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:docPr id="' + id + '" name="' + esc((img && img.name) || 'image') + '"/>' +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + esc((img && img.name) || 'image') + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  function chartDrawing(rid, wCm, hCm, name) {
    var cx = Math.round(wCm * 360000), cy = Math.round(hCm * 360000);
    var id = 900 + (Math.floor(Math.random() * 90));
    return '<w:p><w:pPr><w:jc w:val="center"/><w:spacing w:before="40" w:after="40" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:drawing>' +
      '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:effectExtent l="0" t="0" r="0" b="0"/>' +
      '<wp:docPr id="' + id + '" name="' + esc(name) + '"/>' +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="' + rid + '"/>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  function headerXml(title, org) {
    return O.xmlHeader() +
      '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="' + CONTENT_W + '"/></w:tabs>' +
      '<w:pBdr><w:bottom w:val="single" w:sz="4" w:space="4" w:color="' + LINE + '"/></w:pBdr>' +
      '<w:spacing w:before="0" w:after="60" w:line="240" w:lineRule="auto"/></w:pPr>' +
      '<w:r><w:rPr>' + rPr({ size: 7.6, color: '6B7480' }) + '</w:rPr><w:t xml:space="preserve">' + esc(org + '  |  ' + title) + '</w:t></w:r>' +
      '<w:r><w:rPr>' + rPr({ size: 7.6, color: '6B7480' }) + '</w:rPr><w:tab/></w:r>' +
      '<w:r><w:rPr>' + rPr({ size: 7.6, color: '6B7480' }) + '</w:rPr><w:t xml:space="preserve">' + esc('내부 문서') + '</w:t></w:r>' +
      '</w:p></w:hdr>';
  }

  function footerXml(org, title) {
    return O.xmlHeader() +
      '<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="' + CONTENT_W + '"/></w:tabs>' +
      '<w:pBdr><w:top w:val="single" w:sz="4" w:space="4" w:color="' + LINE + '"/></w:pBdr>' +
      '<w:spacing w:before="60" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>' +
      '<w:r><w:rPr>' + rPr({ size: 7.4, color: MUTED }) + '</w:rPr><w:t xml:space="preserve">' + esc(org + '  ·  ' + title.slice(0, 40)) + '</w:t></w:r>' +
      '<w:r><w:rPr>' + rPr({ size: 7.4, color: MUTED }) + '</w:rPr><w:tab/></w:r>' +
      field('PAGE') +
      '<w:r><w:rPr>' + rPr({ size: 7.4, color: MUTED }) + '</w:rPr><w:t xml:space="preserve"> / </w:t></w:r>' +
      field('NUMPAGES') +
      '</w:p></w:ftr>';
  }

  function stylesXml() {
    return O.xmlHeader() +
      '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:docDefaults><w:rPrDefault><w:rPr>' +
      '<w:rFonts w:ascii="맑은 고딕" w:hAnsi="맑은 고딕" w:eastAsia="맑은 고딕" w:cs="맑은 고딕"/>' +
      '<w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="ko-KR" w:eastAsia="ko-KR"/>' +
      '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="100" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
      '<w:pPr><w:keepNext/><w:spacing w:before="300" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr>' +
      '<w:rPr><w:b/><w:color w:val="' + INK + '"/><w:sz w:val="30"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>' +
      '<w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr>' +
      '<w:rPr><w:b/><w:color w:val="' + INK + '"/><w:sz w:val="22"/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="' + ACCENT + '"/><w:u w:val="single"/></w:rPr></w:style>' +
      '<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>' +
      ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(function (s) {
        return '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="' + LINE + '"/>';
      }).join('') + '</w:tblBorders></w:tblPr></w:style>' +
      '</w:styles>';
  }

  function numberingXml() {
    function lvl(indent, hanging, fmt, text, font) {
      return '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="' + fmt + '"/><w:lvlText w:val="' + text + '"/><w:lvlJc w:val="left"/>' +
        '<w:pPr><w:ind w:left="' + indent + '" w:hanging="' + hanging + '"/></w:pPr>' +
        '<w:rPr><w:rFonts w:ascii="' + font + '" w:hAnsi="' + font + '" w:eastAsia="' + font + '" w:hint="default"/><w:color w:val="' + ACCENT + '"/></w:rPr></w:lvl>';
    }
    return O.xmlHeader() +
      '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>' + lvl(360, 240, 'bullet', '\u25CF', 'Arial') + '</w:abstractNum>' +
      '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="singleLevel"/>' + lvl(426, 426, 'decimal', '%1.', 'Malgun Gothic') + '</w:abstractNum>' +
      '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
      '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
      '</w:numbering>';
  }

  function settingsXml() {
    return O.xmlHeader() +
      '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
      '<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/>' +
      '<w:characterSpacingControl w:val="doNotCompress"/>' +
      '<w:updateFields w:val="true"/>' +
      '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>' +
      '</w:settings>';
  }

  function coreXml(meta, title) {
    return O.xmlHeader() +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ' +
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
      'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(title) + '</dc:title>' +
      '<dc:subject>' + esc(meta.purposeLabel || '문서') + '</dc:subject>' +
      '<dc:creator>' + esc(meta.author || meta.org || '오피스 문서 에이전트') + '</dc:creator>' +
      '<cp:lastModifiedBy>' + esc(meta.author || '오피스 문서 에이전트') + '</cp:lastModifiedBy>' +
      '<cp:keywords>' + esc(meta.org || '') + '</cp:keywords>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + new Date().toISOString().replace(/\.\d+Z$/, 'Z') + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + new Date().toISOString().replace(/\.\d+Z$/, 'Z') + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  function appXml() {
    return O.xmlHeader() +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" ' +
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>오피스 문서 에이전트</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop>' +
      '<Company></Company><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>' +
      '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>';
  }

  function buildPackage(model, ctx) {
    var overrides = [
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>',
      '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>',
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>',
      '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>',
      '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>',
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    ];
    ctx.charts.forEach(function (c) {
      overrides.push('<Override PartName="/' + c.chartPath + '" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>');
    });

    var defaults = '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>';
    if (ctx.charts.length) {
      defaults += '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>';
    }
    var imageParts = [];
    (ctx.images || []).forEach(function (img, i) {
      var ext = /^data:image\/(png|jpe?g)/i.exec(img.dataUrl || '');
      var kind = ext ? (ext[1].toLowerCase() === 'png' ? 'png' : 'jpeg') : 'png';
      if (i === 0) defaults += '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="jpg" ContentType="image/jpeg"/>';
      imageParts.push({ rid: 'rIdImg' + (i + 1), name: 'media/image' + (i + 1) + (kind === 'png' ? '.png' : '.jpg'), kind: kind, dataUrl: img.dataUrl });
      overrides.push('<Override PartName="/word/media/image' + (i + 1) + (kind === 'png' ? '.png' : '.jpg') + '" ContentType="image/' + kind + '"/>');
    });

    var files = [
      { name: '[Content_Types].xml', data: O.xmlHeader() + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + defaults + overrides.join('') + '</Types>' },
      {
        name: '_rels/.rels',
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
          '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
          '</Relationships>'
      },
      { name: 'docProps/core.xml', data: coreXml(ctx.meta, ctx.title) },
      { name: 'docProps/app.xml', data: appXml() },
      { name: 'word/document.xml', data: ctx.documentXml },
      { name: 'word/styles.xml', data: stylesXml() },
      { name: 'word/numbering.xml', data: numberingXml() },
      { name: 'word/settings.xml', data: settingsXml() },
      { name: 'word/header1.xml', data: ctx.header },
      { name: 'word/footer1.xml', data: ctx.footer }
    ];

    var rels = [
      '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
      '<Relationship Id="rIdNum" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>',
      '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>',
      '<Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      '<Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>'
    ];
    ctx.charts.forEach(function (c) {
      rels.push('<Relationship Id="rIdChart' + c.index + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart' + c.index + '.xml"/>');
      files.push({ name: c.chartPath, data: c.xml });
      files.push({
        name: c.relsPath,
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/chartData' + c.index + '.xlsx"/>' +
          '</Relationships>'
      });
      files.push({ name: c.bookPath, data: c.workbook });
    });

    imageParts.forEach(function (im) {
      rels.push('<Relationship Id="' + im.rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="' + im.name + '"/>');
      files.push({ name: 'word/' + im.name, data: dataUrlBytes(im.dataUrl) });
    });

    files.push({
      name: 'word/_rels/document.xml.rels',
      data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels.join('') + '</Relationships>'
    });

    return O.zip(files);
  }

  /* ------------------------------------------------------------- normalize */
  function clean(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/^#{1,6}\s*/, '')
      .replace(/^\s*[-*•·]\s+/, '')
      .replace(/\*\*/g, '')
      .replace(/`/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }

  function dataUrlBytes(dataUrl) {
    var s = String(dataUrl || '');
    var i = s.indexOf(',');
    if (i < 0) return new Uint8Array(0);
    var b64 = s.slice(i + 1);
    if (typeof atob === 'function') {
      var bin = atob(b64);
      var out = new Uint8Array(bin.length);
      for (var k = 0; k < bin.length; k++) out[k] = bin.charCodeAt(k);
      return out;
    }
    return O.utf8(b64);
  }

  global.OOXMLDocx = { build: build, clean: clean };
})(typeof window !== 'undefined' ? window : globalThis);
