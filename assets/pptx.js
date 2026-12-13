/* ==========================================================================
   오피스 문서 에이전트 · pptx.js
   문서 모델 → 편집 가능한 PowerPoint(.pptx) 16:9
   · plan(): 미리보기와 실제 파일이 같은 슬라이드 구성을 쓰도록 하는 단일 계획
   · 모든 글자는 텍스트 상자, 표는 a:tbl, 차트는 c:chart + 임베디드 워크북
   ========================================================================== */
(function (global) {
  'use strict';
  var O = global.OOXML;
  var Charts = global.OOXMLCharts;
  var esc = O.esc;

  var EMU = 914400;
  var SW = 12192000, SH = 6858000;
  var inch = function (v) { return Math.round(v * EMU); };

  var INK = '1A1A1A', DARK = '131A24', ACCENT = '123B6D', ACCENT2 = '2F5F94';
  var MUTED = '5B6470', LINE = 'E3E6EA', MIST = 'F4F6F9', SLATE = '3D4753';

  function solid(c) { return '<a:solidFill><a:srgbClr val="' + c + '"/></a:solidFill>'; }
  function noFill() { return '<a:noFill/>'; }
  function lineXml(c, w) { return '<a:ln w="' + (w || 12700) + '">' + solid(c) + '</a:ln>'; }

  function run(text, o) {
    o = o || {};
    var sz = Math.round((o.size || 11) * 100);
    return '<a:r><a:rPr lang="ko-KR" sz="' + sz + '"' + (o.bold ? ' b="1"' : '') + ' dirty="0"' +
      (o.spacing ? ' spc="' + o.spacing + '"' : '') + '>' +
      solid(o.color || INK) + '<a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/></a:rPr>' +
      '<a:t>' + esc(text) + '</a:t></a:r>';
  }

  function paraRuns(text, o) {
    var parts = String(text === null || text === undefined ? '' : text).split(/(\*\*[^*]+\*\*)/g);
    return parts.filter(function (p) { return p !== ''; }).map(function (p) {
      var bold = /^\*\*[^*]+\*\*$/.test(p);
      return run(bold ? p.slice(2, -2) : p, Object.assign({}, o, { bold: o.bold || bold }));
    }).join('');
  }

  function para(text, o) {
    o = o || {};
    var p = '<a:p><a:pPr algn="' + (o.align || 'l') + '"' +
      (o.marL !== undefined ? ' marL="' + o.marL + '"' : '') +
      (o.indent !== undefined ? ' indent="' + o.indent + '"' : '') + '>' +
      '<a:lnSpc><a:spcPct val="' + Math.round((o.line || 1.3) * 100000) + '"/></a:lnSpc>' +
      '<a:spcBef><a:spcPts val="' + Math.round((o.before || 0) * 100) + '"/></a:spcBef>' +
      '<a:spcAft><a:spcPts val="' + Math.round((o.after === undefined ? 4 : o.after) * 100) + '"/></a:spcAft>';
    p += o.bullet
      ? '<a:buClr><a:srgbClr val="' + (o.bcolor || ACCENT) + '"/></a:buClr><a:buSzPct val="80000"/><a:buFont typeface="Arial"/><a:buChar char="▪"/>'
      : '<a:buNone/>';
    p += '</a:pPr>' + paraRuns(text, o) + '</a:p>';
    return p;
  }

  var shapeId = 2;
  function nextId() { return shapeId++; }

  function textBox(x, y, w, h, paras, o) {
    o = o || {};
    var id = nextId();
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + esc(o.name || ('TextBox ' + id)) + '"/>' +
      '<p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + (o.fill ? solid(o.fill) : '<a:noFill/>') +
      (o.line ? lineXml(o.line, o.lineW) : '<a:ln><a:noFill/></a:ln>') + '</p:spPr>' +
      '<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="' + (o.anchor || 't') + '">' +
      '<a:normAutofit/></a:bodyPr><a:lstStyle/>' + (Array.isArray(paras) ? paras.join('') : paras) + '</p:txBody></p:sp>';
  }

  function rect(x, y, w, h, fill, o) {
    o = o || {};
    var id = nextId();
    return '<p:sp><p:nvSpPr><p:cNvPr id="' + id + '" name="' + esc(o.name || ('Shape ' + id)) + '"/>' +
      '<p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' + (fill ? solid(fill) : '<a:noFill/>') +
      (o.line === false ? '<a:ln><a:noFill/></a:ln>' : (o.line ? lineXml(o.line, o.lineW) : '')) + '</p:spPr>' +
      '<p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>';
  }

  /* ------------------------------------------------------------- 슬라이드 계획
     미리보기와 다운로드가 같은 계획을 쓰므로 슬라이드 수·내용이 어긋나지 않는다. */
  function plan(model) {
    var meta = model.meta || {};
    var purpose = meta.purposeLabel || '제안서';
    var sections = (model.sections || []).filter(function (s) {
      return s && (s.heading || s.bullets || s.paragraphs || s.table);
    });
    var sources = model.sources || [];
    var slides = [];

    slides.push({
      kind: 'cover',
      org: meta.org, dept: meta.dept, title: meta.title, subtitle: meta.subtitle,
      meta: [purpose, meta.author, meta.date].filter(Boolean).join('   ·   ')
    });

    if (sections.length > 1) {
      slides.push({ kind: 'toc', items: sections.map(function (s, i) { return { n: i + 1, heading: s.heading }; }) });
    }

    sections.forEach(function (sec, idx) {
      var bullets = (sec.bullets || []).filter(function (b) { return String(b || '').trim(); });
      var paragraphs = (sec.paragraphs || []).filter(function (p) { return String(p || '').trim(); });
      var body = bullets.length ? bullets : paragraphs.slice(0, 3);
      var table = sec.table;
      var chunks = body.length ? chunk(body, 6) : [[]];

      chunks.forEach(function (group, gi) {
        var slide = {
          kind: 'content', part: idx + 1, purpose: purpose,
          index: slides.length + 1,
          title: sec.heading + (gi > 0 ? ' (계속)' : ''),
          lead: gi === 0 ? sec.lead : '',
          bullets: group,
          table: null,
          note: sec.note || ''
        };
        /* 표: 불릿과 나란히 또는 단독 */
        if (table && table.columns && table.rows.length) {
          var side = group.length <= 4 && table.rows.length <= 6 && gi === chunks.length - 1;
          var rows = {
            caption: table.caption, columns: table.columns,
            rows: table.rows.slice(0, side ? 6 : 8), totalRow: table.totalRow
          };
          if (side) slide.table = Object.assign({}, rows, { side: true });
          else if (gi === 0) slide.table = Object.assign({}, rows, { side: false, under: group.length > 0 });
        }
        slides.push(slide);
      });

      /* 표가 길면 데이터 슬라이드로 이어서 */
      if (table && table.rows.length > 8) {
        chunk(table.rows.slice(8), 10).forEach(function (rows, ci) {
          slides.push({
            kind: 'table', part: idx + 1, title: sec.heading + ' — 데이터' + (ci > 0 ? ' (' + (ci + 1) + ')' : ''),
            caption: table.caption, columns: table.columns, rows: rows, totalRow: false,
            index: slides.length + 1
          });
        });
      }

      if (table && table.chart && table.columns && table.rows.length) {
        var spec = chartSpec(sec);
        if (spec) {
          slides.push({
            kind: 'chart', part: idx + 1, title: (table.chart.title || table.caption || sec.heading),
            spec: spec, index: slides.length + 1,
            note: '차트를 오른쪽 클릭 → 데이터 편집에서 원본 수치를 바꿀 수 있습니다.'
          });
        }
      }
    });

    /* 검증 슬라이드 */
    if (model.claims && model.claims.length) {
      slides.push({ kind: 'verify', index: slides.length + 1, title: '데이터 검증 내역', verification: model.verification, claims: model.claims.slice(0, 6) });
    }

    /* 참고 자료 */
    if (sources.length) {
      slides.push({ kind: 'sources', index: slides.length + 1, title: '참고 자료', items: sources, research: model.research });
    }

    slides.push({
      kind: 'closing', index: slides.length + 1,
      title: (model.closing && model.closing.title) || '감사합니다',
      bullets: ((model.closing && model.closing.bullets) || []).slice(0, 4),
      contact: [meta.org, meta.dept, meta.author, meta.date].filter(Boolean).join('   ·   ')
    });

    return { slides: slides, meta: meta };
  }

  function chartSpec(sec) {
    var t = sec.table || {};
    var chart = t.chart || {};
    var columns = t.columns || [];
    var rows = (t.rows || []).filter(function (r) { return Array.isArray(r); });
    if (rows.length && t.totalRow) rows = rows.slice(0, -1);
    var valueCols = [];
    columns.forEach(function (c, i) {
      if (i === 0) return;
      if (c.type === 'num' || c.type === 'money' || c.type === 'pct') valueCols.push(i);
    });
    if (!valueCols.length) return null;
    return {
      type: chart.type || 'column',
      categories: rows.map(function (r) { return String(r[0] === undefined ? '' : r[0]); }),
      series: valueCols.slice(0, 4).map(function (ci) {
        return { name: columns[ci].label || '', values: rows.map(function (r) { return O.toNumber(r[ci]) || 0; }) };
      }),
      title: chart.title || t.caption || sec.heading,
      fmt: columns[valueCols[0]].type === 'pct' ? '0.0"%"' : '#,##0'
    };
  }

  function chunk(arr, n) {
    var out = [];
    for (var i = 0; i < arr.length; i += n) out.push(arr.slice(i, i + n));
    return out;
  }

  /* ------------------------------------------------------------- 슬라이드 XML */
  function colWidths(cols, rows, total) {
    var weights = cols.map(function (c, i) {
      var m = O.textWidthEm(c.label || '');
      rows.slice(0, 12).forEach(function (r) {
        if (r[i] !== undefined && r[i] !== null) m = Math.max(m, O.textWidthEm(String(r[i])) * 0.8);
      });
      return O.clamp(m, 4, 26);
    });
    var sum = weights.reduce(function (a, b) { return a + b; }, 0) || 1;
    return weights.map(function (w) { return Math.round((w / sum) * total); });
  }

  function tableFrame(x, y, w, cols, rows, o) {
    o = o || {};
    var id = nextId();
    var widths = colWidths(cols, rows, w);
    var headerH = inch(0.34), rowH = inch(o.rowH || 0.31);
    var grid = '<a:tblGrid>' + widths.map(function (cw) { return '<a:gridCol w="' + cw + '"/>'; }).join('') + '</a:tblGrid>';

    function tc(text, opt) {
      opt = opt || {};
      return '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>' +
        '<a:p><a:pPr algn="' + (opt.align || 'l') + '"><a:lnSpc><a:spcPct val="96000"/></a:lnSpc>' +
        '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft><a:buNone/></a:pPr>' +
        paraRuns(text, { size: opt.size || 9, color: opt.color || INK, bold: opt.bold }) + '</a:p></a:txBody>' +
        '<a:tcPr marL="' + inch(0.07) + '" marR="' + inch(0.07) + '" marT="' + inch(0.03) + '" marB="' + inch(0.03) + '" anchor="ctr">' +
        (opt.fill ? '<a:solidFill><a:srgbClr val="' + opt.fill + '"/></a:solidFill>' : '<a:noFill/>') + '</a:tcPr></a:tc>';
    }

    var head = '<a:tr h="' + headerH + '">' + cols.map(function (c) {
      return tc(c.label || '', { bold: true, color: INK, fill: 'EDF1F7', align: isNumeric(c) ? 'r' : 'l', size: o.headSize || 9 });
    }).join('') + '</a:tr>';

    var body = rows.map(function (row, ri) {
      var isTotal = o.totalRow && ri === rows.length - 1;
      return '<a:tr h="' + rowH + '">' + cols.map(function (c, ci) {
        var v = row[ci];
        var kind = c.type || 'text';
        if (kind === 'pct' && typeof v === 'number' && Math.abs(v) <= 1.5 && v !== 0) v = (v * 100).toFixed(1) + '%';
        else if ((kind === 'num' || kind === 'money') && typeof v === 'number') v = O.fmtNumber(v, 1);
        return tc(v === undefined || v === null ? '' : String(v), {
          align: isNumeric(c) ? 'r' : 'l', bold: isTotal,
          fill: isTotal ? 'EFF3F8' : (ri % 2 === 1 ? 'F7F9FB' : 'FFFFFF'),
          size: o.size || 8.6
        });
      }).join('') + '</a:tr>';
    }).join('');

    return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="Table ' + id + '"/>' +
      '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + (headerH + rowH * rows.length) + '"/></p:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
      '<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>' + widths.map(function (cw) { return '<a:gridCol w="' + cw + '"/>'; }).join('') + '</a:tblGrid>' +
      head + body + '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>';
  }

  function isNumeric(c) { return c.type === 'num' || c.type === 'money' || c.type === 'pct'; }

  function chartFrame(x, y, w, h, rid) {
    var id = nextId();
    return '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="' + id + '" name="Chart ' + id + '"/>' +
      '<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="' + x + '" y="' + y + '"/><a:ext cx="' + w + '" cy="' + h + '"/></p:xfrm>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="' + rid + '"/>' +
      '</a:graphicData></a:graphic></p:graphicFrame>';
  }

  function fitSize(items, widthIn, heightIn, base) {
    var size = base;
    for (; size >= 11.5; size -= 0.5) {
      var lines = items.reduce(function (a, t) {
        return a + Math.max(1, Math.ceil((O.textWidthEm(t) * size) / 72 / (widthIn * 0.94)));
      }, 0);
      var h = (lines * size * 1.34) / 72 + items.length * 0.1;
      if (h <= heightIn) return size;
    }
    return 11.5;
  }

  function slideShapes(slide, ctx) {
    var shapes = [];
    var add = function (x) { shapes.push(x); };
    var meta = ctx.meta;

    function footer(dark) {
      add(rect(inch(0.62), inch(6.92), inch(12.1), inch(0.01), dark ? '3A424E' : LINE, { line: false, name: 'Footer Rule' }));
      add(textBox(inch(0.62), inch(6.98), inch(8.6), inch(0.28),
        [para([meta.org, meta.dept].filter(Boolean).join(' · ') + (meta.org || meta.dept ? '   |   ' : '') + (meta.title || ''), { size: 7.2, color: dark ? '8E97A3' : MUTED, line: 1, after: 0 })], { name: 'Footer' }));
      add(textBox(inch(11.2), inch(6.96), inch(1.52), inch(0.3),
        [para(String(slide.index).padStart(2, '0'), { size: 8.4, bold: true, color: dark ? 'C9D1DB' : INK, align: 'r', line: 1, after: 0 })], { name: 'Page No' }));
    }
    function kicker(text) {
      add(textBox(inch(0.62), inch(0.34), inch(10), inch(0.26),
        [para(text, { size: 8, bold: true, color: ACCENT, line: 1, after: 0, spacing: 300 })], { name: 'Kicker' }));
    }
    function titleBlock(text, size) {
      add(textBox(inch(0.62), inch(0.6), inch(11.9), inch(0.8),
        [para(text, { size: size || 22, bold: true, color: INK, line: 1.12, after: 0 })], { name: 'Title' }));
      add(rect(inch(0.62), inch(1.38), inch(12.1), inch(0.012), LINE, { line: false, name: 'Rule' }));
    }

    if (slide.kind === 'cover') {
      add(rect(0, 0, SW, SH, DARK, { line: false, name: 'Background' }));
      add(rect(inch(0.62), inch(0.62), inch(0.62), inch(0.045), ACCENT2, { line: false, name: 'Accent Bar' }));
      add(textBox(inch(0.62), inch(0.8), inch(7), inch(0.3),
        [para((slide.org || '').toUpperCase() + (slide.dept ? '   ·   ' + slide.dept : ''), { size: 9, bold: true, color: 'B9C4D2', line: 1, after: 0, spacing: 220 })], { name: 'Org' }));
      var tSize = slide.title && slide.title.length > 34 ? 30 : 36;
      add(textBox(inch(0.62), inch(2.0), inch(11.8), inch(1.7),
        [para(slide.title || '', { size: tSize, bold: true, color: 'FFFFFF', line: 1.16, after: 0 })], { name: 'Title' }));
      add(rect(inch(0.64), inch(3.62), inch(1.0), inch(0.05), ACCENT2, { line: false, name: 'Title Rule' }));
      if (slide.subtitle) {
        add(textBox(inch(0.62), inch(3.92), inch(10.2), inch(0.9),
          [para(slide.subtitle, { size: 12.5, color: 'C6D0DC', line: 1.4, after: 0 })], { name: 'Subtitle' }));
      }
      add(textBox(inch(0.62), inch(5.75), inch(11.4), inch(0.6),
        [para(slide.meta || '', { size: 9.5, color: '9EA9B7', line: 1.3, after: 0 })], { name: 'Meta' }));
      add(textBox(inch(9.6), inch(6.5), inch(3.1), inch(0.3),
        [para('WORD · PPT · EXCEL', { size: 7, bold: true, color: '5C6B7D', align: 'r', line: 1, after: 0, spacing: 220 })], { name: 'Mark' }));
      return shapes;
    }

    if (slide.kind === 'toc') {
      kicker('CONTENTS');
      add(textBox(inch(0.62), inch(0.66), inch(6), inch(0.7), [para('목차', { size: 26, bold: true, color: INK, line: 1.1, after: 0 })], { name: 'Title' }));
      add(rect(inch(0.62), inch(1.5), inch(12.1), inch(0.012), LINE, { line: false, name: 'Rule' }));
      var items = slide.items.slice(0, 12);
      var two = items.length > 6;
      var half = Math.ceil(items.length / 2);
      items.forEach(function (it, i) {
        var col = two ? (i >= half ? 1 : 0) : 0;
        var row = two ? i % half : i;
        var x = inch(0.62) + col * inch(6.3);
        var y = inch(1.8) + row * inch(0.7);
        add(textBox(x, y, inch(0.6), inch(0.4), [para(String(it.n).padStart(2, '0'), { size: 14, bold: true, color: ACCENT2, line: 1, after: 0 })], { name: 'No' }));
        add(textBox(x + inch(0.62), y + inch(0.03), inch(5.2), inch(0.4), [para(it.heading, { size: 12, color: '2B3440', line: 1.2, after: 0 })], { name: 'Item' }));
      });
      footer();
      return shapes;
    }

    if (slide.kind === 'content') {
      kicker('PART ' + String(slide.part).padStart(2, '0') + '   ·   ' + (slide.purpose || ''));
      titleBlock(slide.title, slide.title && slide.title.length > 30 ? 19 : 22);
      var top = 1.6;
      if (slide.lead) {
        add(textBox(inch(0.62), inch(1.52), inch(11.7), inch(0.42),
          [para(slide.lead, { size: 10.5, color: SLATE, line: 1.35, after: 0 })], { name: 'Lead' }));
        top = 2.02;
      }
      var availH = 6.72 - top;
      if (slide.bullets && slide.bullets.length) {
        var side = slide.table && slide.table.side;
        var textW = side ? 5.7 : 11.9;
        var size = fitSize(slide.bullets, textW - 0.4, availH - 0.15, 17);
        add(textBox(inch(0.62), inch(top), inch(textW), inch(availH),
          slide.bullets.map(function (b) {
            return para(b, { size: size, color: '2B3440', line: 1.34, after: size * 0.6, bullet: true, marL: inch(0.26), indent: -inch(0.26) });
          }), { name: 'Bullets' }));
        if (side) {
          if (slide.table.caption) {
            add(textBox(inch(6.55), inch(top - 0.02), inch(6.2), inch(0.26), [para(slide.table.caption, { size: 8.4, bold: true, color: ACCENT, line: 1, after: 0 })], { name: 'Table Caption' }));
          }
          add(tableFrame(inch(6.55), inch(top + 0.32), inch(6.2), slide.table.columns, slide.table.rows, { totalRow: slide.table.totalRow, size: 9, headSize: 9, rowH: 0.3 }));
        }
      } else if (slide.table) {
        if (slide.table.caption) {
          add(textBox(inch(0.62), inch(top - 0.02), inch(11.9), inch(0.26), [para(slide.table.caption, { size: 8.6, bold: true, color: ACCENT, line: 1, after: 0 })], { name: 'Table Caption' }));
        }
        add(tableFrame(inch(0.62), inch(top + 0.34), inch(12.1), slide.table.columns, slide.table.rows, { totalRow: slide.table.totalRow, size: 10, headSize: 10, rowH: 0.34 }));
      }
      if (slide.note) {
        add(textBox(inch(0.62), inch(6.5), inch(11.9), inch(0.32), [para('※ ' + slide.note, { size: 7.6, color: MUTED, line: 1.1, after: 0 })], { name: 'Note' }));
      }
      footer();
      return shapes;
    }

    if (slide.kind === 'table') {
      kicker('PART ' + String(slide.part).padStart(2, '0') + '   ·   데이터');
      titleBlock(slide.title, 20);
      if (slide.caption) {
        add(textBox(inch(0.62), inch(1.5), inch(11.9), inch(0.26), [para(slide.caption, { size: 8.6, bold: true, color: ACCENT, line: 1, after: 0 })], { name: 'Caption' }));
      }
      add(tableFrame(inch(0.62), inch(1.86), inch(12.1), slide.columns, slide.rows, { size: 10, headSize: 10, rowH: 0.36 }));
      footer();
      return shapes;
    }

    if (slide.kind === 'chart') {
      kicker('PART ' + String(slide.part).padStart(2, '0') + '   ·   차트');
      titleBlock(slide.title, 20);
      add(chartFrame(inch(0.62), inch(1.52), inch(12.1), inch(5.1), slide.rid));
      add(textBox(inch(0.62), inch(6.66), inch(11.9), inch(0.24), [para(slide.note || '', { size: 7.2, color: MUTED, line: 1, after: 0 })], { name: 'Chart Note' }));
      footer();
      return shapes;
    }

    if (slide.kind === 'verify') {
      kicker('APPENDIX   ·   DATA CHECK');
      titleBlock('데이터 검증 내역', 22);
      var v = slide.verification || { summary: {} };
      var s = v.summary || {};
      add(textBox(inch(0.62), inch(1.55), inch(11.9), inch(0.4),
        [para('확인 ' + (s.verified || 0) + '건  ·  단일 출처 ' + (s.single || 0) + '건  ·  불일치 ' + (s.conflict || 0) + '건  ·  미확인 ' + (s.unverified || 0) + '건', { size: 10, bold: true, color: INK, line: 1.2, after: 0 })], { name: 'Summary' }));
      var label = { verified: '확인', single: '단일 출처', conflict: '불일치', unverified: '미확인' };
      var rows = slide.claims.map(function (c) { return [String(c.id), c.text, label[c.status] || c.status, (c.sources || []).map(function (n) { return '[' + n + ']'; }).join(' ')]; });
      add(tableFrame(inch(0.62), inch(2.1), inch(12.1), [{ label: '번호', type: 'text' }, { label: '주장', type: 'text' }, { label: '판정', type: 'text' }, { label: '출처', type: 'text' }], rows, { size: 9, headSize: 9, rowH: 0.4 }));
      add(textBox(inch(0.62), inch(6.4), inch(11.9), inch(0.34), [para('검증은 자동 1패스이며 100% 보장이 아닙니다. 불일치·미확인 항목은 본문에서 값을 병기하거나 추정으로 표시했습니다.', { size: 7.4, color: MUTED, line: 1.1, after: 0 })], { name: 'Caveat' }));
      footer();
      return shapes;
    }

    if (slide.kind === 'sources') {
      kicker('APPENDIX   ·   REFERENCES');
      titleBlock('참고 자료', 22);
      var src = slide.items.slice(0, 8);
      add(textBox(inch(0.62), inch(1.55), inch(11.9), inch(0.3),
        [para('총 ' + slide.items.length + '건 · 조회 ' + ((slide.research && slide.research.collectedAt) || O.isoDate()) + ' · 웹에서 공개된 자료 기준', { size: 8.4, color: MUTED, line: 1.1, after: 0 })], { name: 'Sources Meta' }));
      var y = 1.95;
      src.forEach(function (it) {
        add(textBox(inch(0.62), inch(y), inch(0.6), inch(0.26), [para('[' + it.n + ']', { size: 8.6, bold: true, color: ACCENT, line: 1, after: 0 })], { name: 'Ref No' }));
        add(textBox(inch(1.2), inch(y), inch(8.6), inch(0.26), [para(it.title, { size: 8.6, color: '2B3440', line: 1, after: 0 })], { name: 'Ref Title' }));
        add(textBox(inch(9.9), inch(y), inch(2.9), inch(0.26), [para(it.domain + ' · ' + it.date, { size: 7.4, color: MUTED, align: 'r', line: 1, after: 0 })], { name: 'Ref Domain' }));
        y += 0.52;
      });
      if (slide.items.length > 8) {
        add(textBox(inch(1.2), inch(y), inch(11), inch(0.3), [para('외 ' + (slide.items.length - 8) + '건 — 워드/엑셀 내보내기 또는 원문 링크 참고', { size: 7.6, color: MUTED, line: 1, after: 0 })], { name: 'More' }));
      }
      footer();
      return shapes;
    }

    /* closing */
    add(rect(0, 0, SW, SH, DARK, { line: false, name: 'Background' }));
    add(rect(inch(0.62), inch(1.55), inch(0.62), inch(0.045), ACCENT2, { line: false, name: 'Accent Bar' }));
    add(textBox(inch(0.62), inch(1.8), inch(11), inch(1.0), [para(slide.title || '감사합니다', { size: 34, bold: true, color: 'FFFFFF', line: 1.1, after: 0 })], { name: 'Closing Title' }));
    if (slide.bullets && slide.bullets.length) {
      add(textBox(inch(0.62), inch(3.1), inch(9.8), inch(2.2),
        slide.bullets.map(function (b) { return para(b, { size: 12, color: 'C6D0DC', line: 1.35, after: 6, bullet: true, bcolor: ACCENT2, marL: inch(0.26), indent: -inch(0.26) }); }), { name: 'Closing Points' }));
    }
    add(textBox(inch(0.62), inch(5.9), inch(11.4), inch(0.8), [para(slide.contact || '', { size: 9, color: '8E97A3', line: 1.4, after: 0 })], { name: 'Contact' }));
    return shapes;
  }

  function slideXml(shapes, bg) {
    return O.xmlHeader() +
      '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      '<p:cSld>' + (bg ? '<p:bg><p:bgPr>' + solid(bg) + '<a:effectLst/></p:bgPr></p:bg>' : '') +
      '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      shapes.join('') + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  }

  /* ------------------------------------------------------------- 패키지 */
  function build(model) {
    shapeId = 2;
    var p = plan(model);
    var slides = p.slides;
    var chartSlides = [];
    var files = [];
    var ct = [
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
      '<Default Extension="xml" ContentType="application/xml"/>',
      '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>',
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
      '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
      '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
      '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
      '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
      '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
      '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
      '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    ];

    var slideXmls = [];
    var slideRels = [];

    slides.forEach(function (slide, i) {
      slide.index = i + 1;
      if (slide.kind === 'chart') {
        var n = chartSlides.length + 1;
        slide.rid = 'rIdChart' + n;
        chartSlides.push({ slide: slide, number: n, spec: slide.spec });
      }
      var shapes = slideShapes(slide, { meta: p.meta });
      slideXmls.push({ name: 'ppt/slides/slide' + (i + 1) + '.xml', data: slideXml(shapes, slide.kind === 'cover' || slide.kind === 'closing' ? DARK : null) });
      var rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'];
      if (slide.kind === 'chart') {
        rels.push('<Relationship Id="' + slide.rid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart' + chartSlides.length + '.xml"/>');
      }
      slideRels.push({
        name: 'ppt/slides/_rels/slide' + (i + 1) + '.xml.rels',
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + rels.join('') + '</Relationships>'
      });
      ct.push('<Override PartName="/ppt/slides/slide' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>');
    });

    chartSlides.forEach(function (c) {
      ct.push('<Override PartName="/ppt/charts/chart' + c.number + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>');
    });

    files.push({
      name: '[Content_Types].xml',
      data: O.xmlHeader() + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' + ct.join('') + '</Types>'
    });
    files.push({
      name: '_rels/.rels',
      data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>'
    });
    files.push({ name: 'docProps/core.xml', data: coreXml(p.meta) });
    files.push({ name: 'docProps/app.xml', data: appXml(slides.length) });

    var presRels = [
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
      '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>',
      '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>',
      '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>'
    ];
    var sldIds = '';
    slides.forEach(function (_, i) {
      sldIds += '<p:sldId id="' + (256 + i) + '" r:id="rId' + (10 + i) + '"/>';
      presRels.push('<Relationship Id="rId' + (10 + i) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide' + (i + 1) + '.xml"/>');
    });

    files.push({
      name: 'ppt/presentation.xml',
      data: O.xmlHeader() + '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">' +
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>' +
        '<p:sldIdLst>' + sldIds + '</p:sldIdLst>' +
        '<p:sldSz cx="' + SW + '" cy="' + SH + '"/><p:notesSz cx="6858000" cy="9144000"/>' +
        '<p:defaultTextStyle><a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr></p:defaultTextStyle></p:presentation>'
    });
    files.push({
      name: 'ppt/_rels/presentation.xml.rels',
      data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + presRels.join('') + '</Relationships>'
    });
    files.push({ name: 'ppt/presProps.xml', data: O.xmlHeader() + '<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>' });
    files.push({ name: 'ppt/viewProps.xml', data: O.xmlHeader() + '<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>' });
    files.push({ name: 'ppt/tableStyles.xml', data: O.xmlHeader() + '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>' });
    files.push({ name: 'ppt/theme/theme1.xml', data: themeXml() });
    files.push({ name: 'ppt/slideMasters/slideMaster1.xml', data: masterXml() });
    files.push({
      name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>' +
        '</Relationships>'
    });
    files.push({ name: 'ppt/slideLayouts/slideLayout1.xml', data: layoutXml() });
    files.push({
      name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>' +
        '</Relationships>'
    });

    slideXmls.forEach(function (f) { files.push(f); });
    slideRels.forEach(function (f) { files.push(f); });

    chartSlides.forEach(function (c) {
      var parts = Charts.chartParts(c.spec, 'ppt', c.number, {});
      if (!parts) return;
      files.push({ name: 'ppt/charts/chart' + c.number + '.xml', data: parts.xml });
      files.push({
        name: 'ppt/charts/_rels/chart' + c.number + '.xml.rels',
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/chartData' + c.number + '.xlsx"/>' +
          '</Relationships>'
      });
      files.push({ name: 'ppt/embeddings/chartData' + c.number + '.xlsx', data: parts.workbook });
    });

    return O.zip(files);
  }

  function themeXml() {
    return O.xmlHeader() +
      '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Docs">' +
      '<a:themeElements><a:clrScheme name="Office Docs">' +
      '<a:dk1><a:srgbClr val="1B2430"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
      '<a:dk2><a:srgbClr val="1F4E79"/></a:dk2><a:lt2><a:srgbClr val="F4F6F9"/></a:lt2>' +
      '<a:accent1><a:srgbClr val="1F4E79"/></a:accent1><a:accent2><a:srgbClr val="2E75B6"/></a:accent2>' +
      '<a:accent3><a:srgbClr val="9DC3E6"/></a:accent3><a:accent4><a:srgbClr val="C55A11"/></a:accent4>' +
      '<a:accent5><a:srgbClr val="6B7480"/></a:accent5><a:accent6><a:srgbClr val="A6A6A6"/></a:accent6>' +
      '<a:hlink><a:srgbClr val="2E75B6"/></a:hlink><a:folHlink><a:srgbClr val="1F4E79"/></a:folHlink></a:clrScheme>' +
      '<a:fontScheme name="Office Docs"><a:majorFont><a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/><a:cs typeface=""/></a:majorFont>' +
      '<a:minorFont><a:latin typeface="맑은 고딕"/><a:ea typeface="맑은 고딕"/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
      '<a:fmtScheme name="Office Docs">' +
      '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>' +
      '<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>' +
      '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
      '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
      '</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>';
  }

  function masterXml() {
    return O.xmlHeader() +
      '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">' +
      '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>' +
      '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      '</p:spTree></p:cSld>' +
      '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>' +
      '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>' +
      '<p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="2400" b="1"/></a:lvl1pPr></p:titleStyle>' +
      '<p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="1400"/></a:lvl1pPr></p:bodyStyle>' +
      '<p:otherStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>';
  }

  function layoutXml() {
    return O.xmlHeader() +
      '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">' +
      '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
      '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' +
      '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>';
  }

  function coreXml(meta) {
    return O.xmlHeader() +
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
      '<dc:title>' + esc(meta.title || '') + '</dc:title><dc:subject>' + esc(meta.purposeLabel || '') + '</dc:subject>' +
      '<dc:creator>' + esc(meta.author || meta.org || '오피스 문서 에이전트') + '</dc:creator>' +
      '<cp:lastModifiedBy>' + esc(meta.author || '오피스 문서 에이전트') + '</cp:lastModifiedBy>' +
      '<dcterms:created xsi:type="dcterms:W3CDTF">' + new Date().toISOString().replace(/\.\d+Z$/, 'Z') + '</dcterms:created>' +
      '<dcterms:modified xsi:type="dcterms:W3CDTF">' + new Date().toISOString().replace(/\.\d+Z$/, 'Z') + '</dcterms:modified>' +
      '</cp:coreProperties>';
  }

  function appXml(n) {
    return O.xmlHeader() +
      '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
      '<Application>오피스 문서 에이전트</Application><PresentationFormat>와이드스크린</PresentationFormat>' +
      '<Slides>' + n + '</Slides><Notes>0</Notes><HiddenSlides>0</HiddenSlides><MMClips>0</MMClips>' +
      '<ScaleCrop>false</ScaleCrop><Company></Company><LinksUpToDate>false</LinksUpToDate>' +
      '<SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion></Properties>';
  }

  global.OOXMLPptx = { build: build, plan: plan };
})(typeof window !== 'undefined' ? window : globalThis);
