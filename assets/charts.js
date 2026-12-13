/* ==========================================================================
   오피스 문서 에이전트 · charts.js
   데이터가 살아 있는 OOXML 네이티브 차트.
   · Word/PowerPoint: c:chart part + 임베디드 워크북(xlsx) → '차트 데이터 편집' 가능
   · Excel: 같은 워크시트의 셀 범위를 직접 참조 → 셀을 고치면 차트가 따라온다
   그림(png)으로 굽는 경로는 이 파일에 없다.
   ========================================================================== */
(function (global) {
  'use strict';
  var O = global.OOXML;
  var esc = O.esc;
  var C_NS = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
  var A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  var R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var SS_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  var PALETTE = ['1F4E79', '2E75B6', '9DC3E6', 'C55A11', '7F7F7F', 'A6A6A6'];

  function solid(color) { return '<a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill>'; }
  function lineOf(color, w) { return '<a:ln w="' + (w || 12700) + '">' + solid(color) + '</a:ln>'; }

  function cacheStr(list) {
    return '<c:ptCount val="' + list.length + '"/>' + list.map(function (v, i) {
      return '<c:pt idx="' + i + '"><c:v>' + esc(v) + '</c:v></c:pt>';
    }).join('');
  }
  function cacheNum(list) {
    return '<c:formatCode>General</c:formatCode><c:ptCount val="' + list.length + '"/>' + list.map(function (v, i) {
      var n = Number(v);
      return '<c:pt idx="' + i + '"><c:v>' + (isFinite(n) ? n : 0) + '</c:v></c:pt>';
    }).join('');
  }
  function strRef(ref, list) { return '<c:strRef><c:f>' + esc(ref) + '</c:f><c:strCache>' + cacheStr(list) + '</c:strCache></c:strRef>'; }
  function numRef(ref, list) { return '<c:numRef><c:f>' + esc(ref) + '</c:f><c:numCache>' + cacheNum(list) + '</c:numCache></c:numRef>'; }

  function txPr(size, color, bold) {
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + (size * 100) + '"' + (bold ? ' b="1"' : '') + '>' +
      solid(color) + '<a:latin typeface="Malgun Gothic"/><a:ea typeface="맑은 고딕"/></a:defRPr></a:pPr>' +
      '<a:endParaRPr lang="ko-KR"/></a:p></c:txPr>';
  }

  function catAx(axId, cross, o) {
    o = o || {};
    return '<c:catAx><c:axId val="' + axId + '"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      '<c:delete val="0"/><c:axPos val="' + (o.pos || 'b') + '"/>' +
      '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
      '<c:spPr>' + lineOf('D6DBE2', 6350) + '</c:spPr>' + txPr(7.5, '5B6472') +
      '<c:crossAx val="' + cross + '"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>' +
      '<c:noMultiLvlLbl val="0"/></c:catAx>';
  }
  function valAx(axId, cross, o) {
    o = o || {};
    return '<c:valAx><c:axId val="' + axId + '"/><c:scaling><c:orientation val="minMax"/></c:scaling>' +
      '<c:delete val="0"/><c:axPos val="' + (o.pos || 'l') + '"/>' +
      '<c:majorGridlines><c:spPr><a:ln w="6350">' + solid('EDF0F4') + '</a:ln></c:spPr></c:majorGridlines>' +
      '<c:numFmt formatCode="' + esc(o.fmt || 'General') + '" sourceLinked="0"/>' +
      '<c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
      '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' + txPr(7.5, '84909E') +
      '<c:crossAx val="' + cross + '"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>';
  }

  function dLbls(o) {
    o = o || {};
    if (o.off) return '';
    return '<c:dLbls><c:numFmt formatCode="' + esc(o.fmt || 'General') + '" sourceLinked="0"/>' +
      '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + txPr(7.5, o.color || '2B3440', true) +
      '<c:dLblPos val="' + (o.pos || 'outEnd') + '"/><c:showLegendKey val="0"/><c:showVal val="1"/>' +
      '<c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="' + (o.percent ? 1 : 0) + '"/>' +
      '<c:showBubbleSize val="0"/></c:dLbls>';
  }

  function ser(idx, name, cats, vals, color, o) {
    o = o || {};
    var isLine = o.line;
    var isPie = o.pie;
    var catRef = strRef(o.catRef || ('Sheet1!$A$2:$A$' + (cats.length + 1)), cats);
    var valRef = numRef(o.valRef || ('Sheet1!$' + O.colRef(idx + 1) + '$2:$' + O.colRef(idx + 1) + '$' + (vals.length + 1)), vals);
    var nameRef = strRef(o.nameRef || ('Sheet1!$' + O.colRef(idx + 1) + '$1'), [name]);
    var body = '<c:ser><c:idx val="' + idx + '"/><c:order val="' + idx + '"/>' +
      '<c:tx>' + nameRef + '</c:tx>';
    if (isLine) {
      body += '<c:spPr><a:ln w="28575" cap="rnd">' + solid(color) + '<a:round/></a:ln></c:spPr>' +
        '<c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>' + solid('FFFFFF') + '<a:ln w="15875">' + solid(color) + '</a:ln></c:spPr></c:marker>';
    } else {
      body += '<c:spPr>' + solid(color) + '<a:ln w="6350">' + solid(color) + '</a:ln></c:spPr>' +
        '<c:invertIfNegative val="0"/>';
    }
    if (isPie && o.pointColors) {
      body += o.pointColors.map(function (c, i) {
        return '<c:dPt><c:idx val="' + i + '"/><c:bubble3D val="0"/><c:spPr>' + solid(c) + '</c:spPr></c:dPt>';
      }).join('');
    }
    if (o.dataLabels !== false) body += dLbls(o.labels);
    body += '<c:cat>' + catRef + '</c:cat><c:val>' + valRef + '</c:val>';
    if (isLine) body += '<c:smooth val="0"/>';
    return body + '</c:ser>';
  }

  function chartTitle(text) {
    if (!text) return '<c:autoTitleDeleted val="1"/>';
    return '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000" b="1">' +
      solid('1B2430') + '<a:latin typeface="Malgun Gothic"/><a:ea typeface="맑은 고딕"/></a:defRPr></a:pPr>' +
      '<a:r><a:rPr lang="ko-KR" sz="1000" b="1"/><a:t>' + esc(text) + '</a:t></a:r></a:p></c:rich></c:tx>' +
      '<c:overlay val="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr></c:title>' +
      '<c:autoTitleDeleted val="0"/>';
  }

  function legend(pos) {
    return '<c:legend><c:legendPos val="' + (pos || 't') + '"/><c:overlay val="0"/>' +
      '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>' + txPr(8, '4B5563') + '</c:legend>';
  }

  /* spec: { type:'column'|'bar'|'line'|'pie', categories, series:[{name,values,color,refs}], title, fmt } */
  function chartXml(spec, opts) {
    opts = opts || {};
    var type = spec.type || 'column';
    var cats = spec.categories || [];
    var seriesList = (spec.series || []).filter(function (s) { return s && (s.values || []).length; });
    if (!seriesList.length) return null;
    var ax = { a: 61200001, b: 61200002 };
    var inner = '';
    var addAxes = true;

    if (type === 'pie') {
      var s0 = seriesList[0];
      var colors = cats.map(function (_, i) { return PALETTE[i % PALETTE.length]; });
      inner = '<c:pieChart><c:varyColors val="1"/>' +
        ser(0, s0.name || '값', cats, s0.values, PALETTE[0], {
          pie: true, pointColors: colors, catRef: s0.refs && s0.refs.cat, valRef: s0.refs && s0.refs.val,
          nameRef: s0.refs && s0.refs.name, dataLabels: true,
          labels: { percent: true, pos: 'bestFit', fmt: '0.0%', color: 'FFFFFF' }
        }) +
        '<c:firstSliceAng val="0"/></c:pieChart>';
      addAxes = false;
    } else if (type === 'line') {
      inner = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
        seriesList.map(function (s, i) {
          return ser(i, s.name, cats, s.values, s.color || PALETTE[i % PALETTE.length], {
            line: true, catRef: s.refs && s.refs.cat, valRef: s.refs && s.refs.val, nameRef: s.refs && s.refs.name,
            labels: { pos: 't', fmt: spec.fmt || 'General' }
          });
        }).join('') +
        '<c:marker val="1"/><c:axId val="' + ax.a + '"/><c:axId val="' + ax.b + '"/></c:lineChart>';
    } else {
      var barDir = type === 'bar' ? 'bar' : 'col';
      inner = '<c:barChart><c:barDir val="' + barDir + '"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
        seriesList.map(function (s, i) {
          return ser(i, s.name, cats, s.values, s.color || PALETTE[i % PALETTE.length], {
            catRef: s.refs && s.refs.cat, valRef: s.refs && s.refs.val, nameRef: s.refs && s.refs.name,
            labels: { pos: 'outEnd', fmt: spec.fmt || 'General', color: '3B4450' }
          });
        }).join('') +
        '<c:gapWidth val="60"/><c:overlap val="-10"/>' +
        '<c:axId val="' + ax.a + '"/><c:axId val="' + ax.b + '"/></c:barChart>';
    }

    var axes = '';
    if (addAxes) {
      axes = (type === 'bar' ? catAx(ax.a, ax.b, { pos: 'l' }) + valAx(ax.b, ax.a, { pos: 'b', fmt: spec.fmt })
        : catAx(ax.a, ax.b, { pos: 'b' }) + valAx(ax.b, ax.a, { pos: 'l', fmt: spec.fmt }));
    }

    return O.xmlHeader() +
      '<c:chartSpace xmlns:c="' + C_NS + '" xmlns:a="' + A_NS + '" xmlns:r="' + R_NS + '">' +
      '<c:roundedCorners val="0"/>' +
      '<c:chart>' + chartTitle(spec.title) +
      '<c:plotArea><c:layout/>' + inner + axes + '</c:plotArea>' +
      (seriesList.length > 1 || type === 'pie' ? legend(type === 'pie' ? 'r' : 't') : '') +
      '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
      (opts.embedded ? '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>' : '') +
      '<c:printSettings><c:headerFooter/><c:pageMargins b="0.75" l="0.7" r="0.7" t="0.75" header="0.3" footer="0.3"/>' +
      '<c:pageSetup/></c:printSettings>' +
      '</c:chartSpace>';
  }

  /* ---------------------------------------------------- 임베디드 워크북(xlsx)
     Word/PowerPoint의 '차트 데이터 편집'이 여는 실제 스프레드시트. */
  function inlineCell(ref, value, style) {
    var s = style ? ' s="' + style + '"' : '';
    if (typeof value === 'number' && isFinite(value)) return '<c r="' + ref + '"' + s + '><v>' + value + '</v></c>';
    return '<c r="' + ref + '"' + s + ' t="inlineStr"><is><t xml:space="preserve">' + esc(value) + '</t></is></c>';
  }

  function embeddedWorkbook(categories, series, sheetName) {
    var name = sheetName || 'Sheet1';
    var cols = series.length + 1;
    var rows = [];
    var header = ['구분'].concat(series.map(function (s) { return s.name || '값'; }));
    rows.push(header);
    categories.forEach(function (c, i) {
      var row = [String(c)];
      series.forEach(function (s) { row.push(Number(s.values[i]) || 0); });
      rows.push(row);
    });

    var sheetData = rows.map(function (row, r) {
      return '<row r="' + (r + 1) + '">' + row.map(function (v, c) {
        var ref = O.colRef(c) + (r + 1);
        var style = r === 0 ? 1 : (c > 0 ? 2 : 0);
        return inlineCell(ref, v, style);
      }).join('') + '</row>';
    }).join('');

    var colsXml = '<cols><col min="1" max="1" width="22" customWidth="1"/>' +
      series.map(function (_, i) {
        var n = i + 2;
        return '<col min="' + n + '" max="' + n + '" width="16" customWidth="1"/>';
      }).join('') + '</cols>';

    var sheet = O.xmlHeader() +
      '<worksheet xmlns="' + SS_NS + '" xmlns:r="' + R_NS + '">' +
      '<dimension ref="A1:' + O.colRef(cols - 1) + rows.length + '"/>' +
      '<sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="15"/>' + colsXml +
      '<sheetData>' + sheetData + '</sheetData>' +
      '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>' +
      '</worksheet>';

    var styles = O.xmlHeader() +
      '<styleSheet xmlns="' + SS_NS + '">' +
      '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0"/></numFmts>' +
      '<fonts count="2">' +
      '<font><sz val="10"/><color rgb="FF1B2430"/><name val="맑은 고딕"/></font>' +
      '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="맑은 고딕"/></font>' +
      '</fonts>' +
      '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill></fills>' +
      '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="3">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>';

    var files = [
      {
        name: '[Content_Types].xml',
        data: O.xmlHeader() + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Default Extension="xml" ContentType="application/xml"/>' +
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
          '</Types>'
      },
      {
        name: '_rels/.rels',
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
          '</Relationships>'
      },
      {
        name: 'xl/workbook.xml',
        data: O.xmlHeader() + '<workbook xmlns="' + SS_NS + '" xmlns:r="' + R_NS + '"><sheets>' +
          '<sheet name="' + esc(name) + '" sheetId="1" r:id="rId1"/></sheets></workbook>'
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        data: O.xmlHeader() + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
          '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>' +
          '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
          '</Relationships>'
      },
      { name: 'xl/styles.xml', data: styles },
      { name: 'xl/worksheets/sheet1.xml', data: sheet }
    ];
    return O.zip(files);
  }

  /* 차트 하나를 문서에 넣는 데 필요한 부품 묶음 */
  function chartParts(spec, host, index, opts) {
    opts = opts || {};
    var cats = spec.categories || [];
    var series = spec.series || [];
    var xml = chartXml(spec, { embedded: host !== 'xlsx' });
    if (!xml) return null;
    var book = host === 'xlsx' ? null : embeddedWorkbook(cats, series, opts.sheetName);
    return {
      index: index,
      xml: xml,
      workbook: book,
      chartPath: host + '/charts/chart' + index + '.xml',
      relsPath: host + '/charts/_rels/chart' + index + '.xml.rels',
      bookPath: book ? host + '/embeddings/chartData' + index + '.xlsx' : null
    };
  }

  global.OOXMLCharts = {
    chartXml: chartXml,
    chartParts: chartParts,
    embeddedWorkbook: embeddedWorkbook,
    PALETTE: PALETTE
  };
})(typeof window !== 'undefined' ? window : globalThis);
