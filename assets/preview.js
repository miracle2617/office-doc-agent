/* ==========================================================================
   오피스 문서 에이전트 · preview.js
   결과 미리보기(워드=A4 페이지, 피피티=16:9 슬라이드, 엑셀=시트 그리드)와
   생성 연출(커서·타이핑·표 채움·차트 성장). 모든 텍스트는 textContent로만 넣는다.
   ========================================================================== */
(function (global) {
  'use strict';
  var O = global.OOXML;
  var P = {};

  /* 애니메이션 단일 배율 — 숫자를 키우면 느려지고 줄이면 빨라진다. */
  var ANIM_SPEED = 1;
  var BASE_MS = 15000;

  function el(tag, cls, text) {
    var n = document.createElement(tag);
    if (cls) n.className = cls;
    if (text !== undefined && text !== null) n.textContent = String(text);
    return n;
  }
  function svgEl(tag, attrs) {
    var n = document.createElementNS('http://www.w3.org/2000/svg', tag);
    Object.keys(attrs || {}).forEach(function (k) { n.setAttribute(k, attrs[k]); });
    return n;
  }
  function fmtCell(v, type) {
    if (v === null || v === undefined || v === '') return '';
    if (type === 'pct') {
      var p = typeof v === 'number' ? v : O.toNumber(v);
      if (p === null) return String(v);
      var pv = Math.abs(p) >= 1.5 ? p / 100 : p;
      return (pv * 100).toFixed(1).replace(/\.0$/, '') + '%';
    }
    if (type === 'money' || type === 'num') {
      var n = typeof v === 'number' ? v : O.toNumber(v);
      if (n === null) return String(v);
      return O.fmtNumber(n, Number.isInteger(n) ? 0 : 1);
    }
    return String(v);
  }
  function isNumCol(c) { return c.type === 'num' || c.type === 'money' || c.type === 'pct'; }

  /* --------------------------------------------------------------- 공통 조각 */
  function tableBlock(table, opts) {
    opts = opts || {};
    var wrap = el('div', 'tbl-wrap');
    if (table.caption) wrap.appendChild(el('div', 'tbl-cap', '표. ' + table.caption));
    var scroll = el('div', 'tbl-scroll');
    var t = el('table', 'tbl');
    var thead = el('thead');
    var trh = el('tr');
    (table.columns || []).forEach(function (c) {
      var th = el('th', null, c.label);
      th.dataset.anim = 'cell';
      if (isNumCol(c)) th.style.textAlign = 'right';
      trh.appendChild(th);
    });
    thead.appendChild(trh);
    t.appendChild(thead);
    var tbody = el('tbody');
    (table.rows || []).forEach(function (row, ri) {
      var isTotal = table.totalRow && ri === table.rows.length - 1;
      var tr = el('tr', isTotal ? 'total' : null);
      (table.columns || []).forEach(function (c, ci) {
        var td = el('td', isNumCol(c) ? 'num' : null, fmtCell(row[ci], c.type));
        td.dataset.anim = 'cell';
        tr.appendChild(td);
      });
      tbody.appendChild(tr);
    });
    t.appendChild(tbody);
    scroll.appendChild(t);
    wrap.appendChild(scroll);
    return wrap;
  }

  function chartBlock(table, chart, opts) {
    opts = opts || {};
    var cols = table.columns || [];
    var rows = (table.rows || []).filter(function (r) { return Array.isArray(r); });
    if (table.totalRow) rows = rows.slice(0, -1);
    var valueCols = [];
    cols.forEach(function (c, i) { if (i > 0 && isNumCol(c)) valueCols.push(i); });
    if (!valueCols.length) return null;
    var cats = rows.map(function (r) { return String(r[0] === undefined ? '' : r[0]); }).slice(0, 10);
    if (!cats.length) return null;
    var series = valueCols.slice(0, 2).map(function (ci) {
      return { label: cols[ci].label, values: rows.slice(0, 10).map(function (r) { return O.toNumber(r[ci]) || 0; }), type: cols[ci].type };
    });
    var type = (chart && chart.type) || 'column';
    var box = el('div', 'chart-box');
    box.appendChild(el('div', 'ch-title', '그림. ' + ((chart && chart.title) || table.caption || '차트')));

    if (type === 'line') {
      var maxV = 0;
      series.forEach(function (s) { s.values.forEach(function (v) { maxV = Math.max(maxV, Math.abs(v)); }); });
      maxV = maxV || 1;
      var W = 420, H = 140, pad = 6;
      var svg = svgEl('svg', { viewBox: '0 0 ' + W + ' ' + H, width: '100%', height: '140', preserveAspectRatio: 'none' });
      [0.25, 0.5, 0.75, 1].forEach(function (g) {
        svg.appendChild(svgEl('line', { x1: 0, y1: H - H * g, x2: W, y2: H - H * g, stroke: '#F0F2F5', 'stroke-width': 1 }));
      });
      series.forEach(function (s, si) {
        var pts = s.values.map(function (v, i) {
          var x = s.values.length === 1 ? 0 : (i / (s.values.length - 1)) * W;
          var y = H - pad - (Math.abs(v) / maxV) * (H - pad * 2);
          return x.toFixed(1) + ',' + y.toFixed(1);
        });
        svg.appendChild(svgEl('polyline', {
          points: pts.join(' '), fill: 'none', stroke: si === 0 ? '#123B6D' : '#2F5F94',
          'stroke-width': 2.2, 'stroke-linejoin': 'round', 'stroke-linecap': 'round'
        }));
        s.values.forEach(function (v, i) {
          var x = s.values.length === 1 ? 0 : (i / (s.values.length - 1)) * W;
          var y = H - pad - (Math.abs(v) / maxV) * (H - pad * 2);
          svg.appendChild(svgEl('circle', { cx: x, cy: y, r: 2.6, fill: '#fff', stroke: si === 0 ? '#123B6D' : '#2F5F94', 'stroke-width': 1.8 }));
        });
      });
      box.appendChild(svg);
      box.dataset.anim = 'chart';
    } else {
      var max = 0;
      series.forEach(function (s) { s.values.forEach(function (v) { max = Math.max(max, v); }); });
      max = max || 1;
      var plot = el('div', 'ch-plot');
      cats.forEach(function (cat, i) {
        var col = el('div', 'ch-col');
        var val = el('div', 'ch-val', fmtCell(series[0].values[i], series[0].type));
        col.appendChild(val);
        var bar = el('div', 'ch-bar' + (series.length > 1 && i % 2 ? ' alt' : ''));
        bar.style.height = Math.max(2, Math.round((series[0].values[i] / max) * 100)) + '%';
        bar.dataset.anim = 'bar';
        col.appendChild(bar);
        plot.appendChild(col);
        col.title = cat + ' ' + fmtCell(series[0].values[i], series[0].type);
      });
      box.appendChild(plot);
      var xAxis = el('div', 'ch-x');
      cats.forEach(function (c) { xAxis.appendChild(el('span', null, c)); });
      box.appendChild(xAxis);
      if (series.length > 1) {
        var lg = el('div', 'ch-legend');
        series.forEach(function (s, i) {
          var item = el('span');
          item.appendChild(el('i', i ? 'alt' : null));
          item.appendChild(document.createTextNode(s.label));
          lg.appendChild(item);
        });
        box.appendChild(lg);
      }
    }
    return box;
  }

  /* ------------------------------------------------------------------ DOCX */
  function renderDocx(root, model) {
    var meta = model.meta || {};
    var sections = model.sections || [];
    var chap = 0;

    /* 표지 */
    var cover = el('div', 'doc-page doc-cover');
    cover.appendChild(el('div', 'c-rule'));
    if (meta.confidential) cover.appendChild(el('div', 'c-org', meta.confidential));
    cover.appendChild(el('div', 'c-org', [meta.org, meta.dept].filter(Boolean).join('  ·  ') || 'OFFICE DOCUMENT'));
    cover.appendChild(el('div', 'c-kicker', (meta.purposeLabel || '보고서').toUpperCase()));
    var title = el('h1', null, meta.title);
    title.dataset.anim = 'type';
    cover.appendChild(title);
    if (meta.subtitle) {
      var sub = el('div', 'c-sub', meta.subtitle);
      sub.dataset.anim = 'fade';
      cover.appendChild(sub);
    }
    var cm = el('div', 'c-meta');
    [['작성', meta.author], ['문서 유형', meta.purposeLabel], ['작성일', meta.date]].forEach(function (row) {
      if (!row[1]) return;
      var d = el('div');
      d.appendChild(el('span', null, row[0]));
      d.appendChild(document.createTextNode(row[1]));
      cm.appendChild(d);
    });
    cover.appendChild(cm);
    cover.dataset.anim = 'page';
    root.appendChild(cover);

    /* 목차 */
    var tocEntries = sections.map(function (s, i) { return { n: i + 1, title: s.heading }; });
    if ((model.sources || []).length) tocEntries.push({ n: tocEntries.length + 1, title: '참고 자료' });
    if ((model.claims || []).length) tocEntries.push({ n: tocEntries.length + 1, title: '데이터 검증 내역' });

    if (tocEntries.length > 1) {
      var toc = el('div', 'doc-page');
      toc.appendChild(headerRow(meta));
      toc.appendChild(el('div', 'c-kicker', 'CONTENTS'));
      var th = el('h2', null, '목차');
      th.style.fontSize = '22px';
      th.style.borderBottom = '2px solid #123B6D';
      th.style.paddingBottom = '10px';
      th.dataset.anim = 'type';
      toc.appendChild(th);
      var list = el('div', 'doc-toc');
      tocEntries.forEach(function (e) {
        var row = el('div', 'toc-row');
        row.appendChild(el('span', 'toc-n', String(e.n).padStart(2, '0')));
        row.appendChild(el('span', 'toc-t', e.title));
        row.dataset.anim = 'fade';
        list.appendChild(row);
      });
      toc.appendChild(list);
      toc.appendChild(footerRow(meta, 2));
      toc.dataset.anim = 'page';
      root.appendChild(toc);
    }

    /* 본문 페이지 나누기 */
    var pages = [];
    var cur = [];
    var weight = 0;
    sections.forEach(function (sec) {
      var w = 1 + (sec.bullets || []).length * 0.32 + (sec.paragraphs || []).length * 0.7 + (sec.table ? 1.6 : 0) + (sec.lead ? 0.4 : 0);
      if (cur.length && (weight + w > 4.4 || cur.length >= 3)) {
        pages.push(cur); cur = []; weight = 0;
      }
      cur.push(sec); weight += w;
    });
    if (cur.length) pages.push(cur);
    if (!pages.length) pages.push([]);

    pages.forEach(function (pageSections, pi) {
      var page = el('div', 'doc-page');
      page.appendChild(headerRow(meta));

      if (pi === 0 && (model.summary || []).length) {
        var box = el('div', 'doc-summary');
        box.appendChild(el('b', null, '요약'));
        var ul = el('ul');
        model.summary.forEach(function (s, i) {
          var li = el('li', null, s);
          li.dataset.anim = i === 0 ? 'fade' : 'fade';
          ul.appendChild(li);
        });
        box.appendChild(ul);
        page.appendChild(box);
      }

      pageSections.forEach(function (sec) {
        chap++;
        var wrap = el('div', 'doc-sec');
        wrap.appendChild(el('div', 's-kicker', String(chap).padStart(2, '0') + '  ·  SECTION'));
        var h = el('h2', null, sec.heading);
        h.dataset.anim = 'type';
        wrap.appendChild(h);
        if (sec.lead) {
          var lead = el('div', 's-lead', sec.lead);
          lead.dataset.anim = 'fade';
          wrap.appendChild(lead);
        }
        (sec.paragraphs || []).forEach(function (p) {
          var para = el('p', null, p);
          para.dataset.anim = 'fade';
          wrap.appendChild(para);
        });
        if ((sec.bullets || []).length) {
          var bul = el('ul');
          sec.bullets.forEach(function (b) {
            var li = el('li', null, b);
            li.dataset.anim = 'fade';
            bul.appendChild(li);
          });
          wrap.appendChild(bul);
        }
        if (sec.table) {
          var tb = tableBlock(sec.table);
          wrap.appendChild(tb);
          if (sec.table.chart) {
            var cb = chartBlock(sec.table, sec.table.chart);
            if (cb) wrap.appendChild(cb);
          }
        }
        if (sec.note) wrap.appendChild(el('div', 'doc-note', '※ ' + sec.note));
        page.appendChild(wrap);
      });

      page.appendChild(footerRow(meta, pi + 2 + (tocEntries.length > 1 ? 1 : 0)));
      page.dataset.anim = 'page';
      root.appendChild(page);
    });

    /* 참고 자료 */
    if ((model.sources || []).length) {
      var sp = el('div', 'doc-page doc-appx');
      sp.appendChild(headerRow(meta));
      sp.appendChild(el('div', 's-kicker', 'APPENDIX'));
      sp.appendChild(el('h2', null, '참고 자료'));
      sp.appendChild(el('p', null, '웹에서 공개된 자료를 검색해 반영했습니다. 조회 ' +
        ((model.research && model.research.collectedAt) || meta.date) +
        ' · 검색어 ' + (((model.research && model.research.queries) || []).length) + '건 · 출처 ' + model.sources.length + '건'));
      var src = el('div', 'doc-src');
      model.sources.forEach(function (s) {
        var d = el('div', 'src');
        d.appendChild(el('b', null, '[' + s.n + ']'));
        d.appendChild(document.createTextNode(s.title));
        d.appendChild(el('span', null, (s.domain || '') + ' · ' + (s.date || '') + ' · ' + s.url));
        src.appendChild(d);
      });
      sp.appendChild(src);
      sp.appendChild(footerRow(meta, 0));
      root.appendChild(sp);
    }

    /* 검증 부록 */
    if ((model.claims || []).length) {
      var vp = el('div', 'doc-page doc-appx');
      vp.appendChild(headerRow(meta));
      vp.appendChild(el('div', 's-kicker', 'APPENDIX'));
      vp.appendChild(el('h2', null, '데이터 검증 내역'));
      var vs = (model.verification && model.verification.summary) || {};
      var vline = el('p', null, '확인 ' + (vs.verified || 0) + '건 · 단일 출처 ' + (vs.single || 0) + '건 · 불일치 ' + (vs.conflict || 0) + '건 · 미확인 ' + (vs.unverified || 0) + '건');
      vline.style.fontWeight = '700';
      vp.appendChild(vline);
      var label = { verified: '확인', single: '단일 출처', conflict: '불일치', unverified: '미확인' };
      vp.appendChild(tableBlock({
        columns: [{ label: '번호', type: 'text' }, { label: '주장', type: 'text' }, { label: '판정', type: 'text' }, { label: '출처', type: 'text' }, { label: '비고', type: 'text' }],
        rows: model.claims.map(function (c) {
          return [String(c.id), c.text, label[c.status] || c.status, (c.sources || []).map(function (n) { return '[' + n + ']'; }).join(' '), c.note || ''];
        }),
        totalRow: false
      }));
      vp.appendChild(el('div', 'doc-note', '검증은 자동 1패스로 수행되었으며 100% 보장이 아닙니다. 불일치·미확인 항목은 본문에서 값을 병기하거나 추정으로 표시했습니다.'));
      vp.appendChild(footerRow(meta, 0));
      root.appendChild(vp);
    }

    /* 첨부 이미지 */
    if ((model.images || []).length) {
      var ip = el('div', 'doc-page doc-appx');
      ip.appendChild(headerRow(meta));
      ip.appendChild(el('h2', null, '첨부 이미지'));
      model.images.forEach(function (img, i) {
        ip.appendChild(el('div', 'tbl-cap', '첨부 ' + (i + 1) + ' · ' + img.name));
        var im = el('img');
        im.src = img.dataUrl;
        im.alt = img.name;
        im.style.width = '100%';
        im.style.borderRadius = '4px';
        im.style.border = '1px solid #E3E6EA';
        ip.appendChild(im);
      });
      ip.appendChild(footerRow(meta, 0));
      root.appendChild(ip);
    }
    return { pages: root.querySelectorAll('.doc-page').length };
  }

  function headerRow(meta) {
    var h = el('div', 'p-head');
    h.appendChild(el('span', null, [meta.org, meta.title].filter(Boolean).join('  |  ')));
    h.appendChild(el('span', null, '내부 문서'));
    return h;
  }
  function footerRow(meta, pageNo) {
    var f = el('div', 'p-foot');
    f.appendChild(el('span', null, [meta.org, meta.dept].filter(Boolean).join(' · ')));
    f.appendChild(el('span', null, pageNo ? pageNo + ' / N' : ''));
    return f;
  }

  /* ------------------------------------------------------------------ PPTX */
  function renderPptx(root, model) {
    var plan = global.OOXMLPptx.plan(model);
    var meta = model.meta || {};
    var slides = plan.slides;
    slides.forEach(function (s, idx) {
      var slide = el('div', 'slide' + (s.kind === 'cover' || s.kind === 'closing' ? ' dark' : ''));
      slide.dataset.anim = 'page';
      var inner = el('div', 'slide-inner');

      if (s.kind === 'cover') {
        inner.appendChild(el('div', 'sk-org', [s.org, s.dept].filter(Boolean).join('   ·   ').toUpperCase()));
        var ct = el('div', 'sk-title', s.title);
        ct.dataset.anim = 'type';
        ct.style.marginTop = '7cqw';
        inner.appendChild(ct);
        inner.appendChild(el('div', 'sk-cover-rule'));
        if (s.subtitle) inner.appendChild(el('div', 'sk-sub', s.subtitle));
        inner.appendChild(el('div', 'sk-meta', s.meta));
      } else if (s.kind === 'toc') {
        inner.appendChild(el('div', 'sk-kicker', 'CONTENTS'));
        var tt = el('div', 'sk-title', '목차');
        tt.dataset.anim = 'type';
        inner.appendChild(tt);
        inner.appendChild(el('div', 'sk-rule'));
        var toc = el('div', 'sk-toc');
        s.items.forEach(function (it) {
          var d = el('div');
          d.appendChild(el('b', null, String(it.n).padStart(2, '0')));
          d.appendChild(document.createTextNode(it.heading));
          d.dataset.anim = 'fade';
          toc.appendChild(d);
        });
        inner.appendChild(toc);
      } else if (s.kind === 'content') {
        inner.appendChild(el('div', 'sk-kicker', 'PART ' + String(s.part).padStart(2, '0') + '   ·   ' + (s.purpose || '')));
        var t = el('div', 'sk-title', s.title);
        t.dataset.anim = 'type';
        inner.appendChild(t);
        inner.appendChild(el('div', 'sk-rule'));
        if (s.lead) {
          var ld = el('div', 'sk-lead', s.lead);
          ld.dataset.anim = 'fade';
          inner.appendChild(ld);
        }
        var body = el('div', 'sk-body');
        if (s.bullets && s.bullets.length) {
          var ul = el('ul', 'sk-bullets');
          s.bullets.forEach(function (b) {
            var li = el('li', null, b);
            li.dataset.anim = 'fade';
            ul.appendChild(li);
          });
          body.appendChild(ul);
        }
        if (s.table) {
          var tw = el('div', 'sk-table');
          tw.appendChild(tableBlock({ caption: '', columns: s.table.columns, rows: s.table.rows, totalRow: s.table.totalRow }));
          body.appendChild(tw);
        }
        inner.appendChild(body);
        if (s.note) inner.appendChild(el('div', 'sk-note', '※ ' + s.note));
      } else if (s.kind === 'table') {
        inner.appendChild(el('div', 'sk-kicker', 'PART ' + String(s.part).padStart(2, '0') + '   ·   데이터'));
        var dt = el('div', 'sk-title', s.title);
        dt.dataset.anim = 'type';
        inner.appendChild(dt);
        inner.appendChild(el('div', 'sk-rule'));
        inner.appendChild(tableBlock({ caption: s.caption, columns: s.columns, rows: s.rows, totalRow: false }));
      } else if (s.kind === 'chart') {
        inner.appendChild(el('div', 'sk-kicker', 'PART ' + String(s.part).padStart(2, '0') + '   ·   차트'));
        var cht = el('div', 'sk-title', s.title);
        cht.dataset.anim = 'type';
        inner.appendChild(cht);
        inner.appendChild(el('div', 'sk-rule'));
        var fake = {
          columns: s.spec.series.map(function (ser, i) { return { label: ser.name, type: 'num' }; }).reduce(function (acc, c) { return acc.concat([c]); }, [{ label: '', type: 'text' }]),
          rows: s.spec.categories.map(function (c, ri) {
            return [c].concat(s.spec.series.map(function (ser) { return ser.values[ri]; }));
          })
        };
        var cb = chartBlock(fake, { type: s.spec.type, title: s.title });
        if (cb) { cb.style.border = 'none'; cb.style.padding = '0'; cb.style.margin = '0'; inner.appendChild(cb); }
        if (s.note) inner.appendChild(el('div', 'sk-note', s.note));
      } else if (s.kind === 'verify') {
        inner.appendChild(el('div', 'sk-kicker', 'APPENDIX   ·   DATA CHECK'));
        var vt = el('div', 'sk-title', '데이터 검증 내역');
        vt.dataset.anim = 'type';
        inner.appendChild(vt);
        inner.appendChild(el('div', 'sk-rule'));
        var vsum = s.verification && s.verification.summary ? s.verification.summary : {};
        inner.appendChild(el('div', 'sk-lead', '확인 ' + (vsum.verified || 0) + '건 · 단일 출처 ' + (vsum.single || 0) + '건 · 불일치 ' + (vsum.conflict || 0) + '건 · 미확인 ' + (vsum.unverified || 0) + '건'));
        var lbl = { verified: '확인', single: '단일 출처', conflict: '불일치', unverified: '미확인' };
        inner.appendChild(tableBlock({
          columns: [{ label: '번호', type: 'text' }, { label: '주장', type: 'text' }, { label: '판정', type: 'text' }, { label: '출처', type: 'text' }],
          rows: s.claims.map(function (c) { return [String(c.id), c.text, lbl[c.status] || c.status, (c.sources || []).map(function (n) { return '[' + n + ']'; }).join(' ')]; })
        }));
        inner.appendChild(el('div', 'sk-note', '자동 1패스 검증이며 100% 보장이 아닙니다.'));
      } else if (s.kind === 'sources') {
        inner.appendChild(el('div', 'sk-kicker', 'APPENDIX   ·   REFERENCES'));
        var st = el('div', 'sk-title', '참고 자료');
        st.dataset.anim = 'type';
        inner.appendChild(st);
        inner.appendChild(el('div', 'sk-rule'));
        var box = el('div', 'sk-src');
        s.items.slice(0, 9).forEach(function (it) {
          var d = el('div');
          d.appendChild(el('b', null, '[' + it.n + '] '));
          d.appendChild(document.createTextNode(it.title + '  '));
          d.appendChild(el('span', null, it.domain + ' · ' + it.date));
          d.dataset.anim = 'fade';
          box.appendChild(d);
        });
        inner.appendChild(box);
        if (s.items.length > 9) inner.appendChild(el('div', 'sk-note', '외 ' + (s.items.length - 9) + '건'));
      } else {
        var clt = el('div', 'sk-title', s.title);
        clt.dataset.anim = 'type';
        inner.appendChild(clt);
        inner.appendChild(el('div', 'sk-cover-rule'));
        if (s.bullets && s.bullets.length) {
          var cul = el('ul', 'sk-bullets');
          s.bullets.forEach(function (b) { var li = el('li', null, b); li.dataset.anim = 'fade'; cul.appendChild(li); });
          inner.appendChild(cul);
        }
        inner.appendChild(el('div', 'sk-meta', s.contact));
      }

      if (s.kind !== 'cover' && s.kind !== 'closing') {
        var f = el('div', 'sk-foot');
        f.appendChild(el('span', null, [meta.org, meta.dept].filter(Boolean).join(' · ') + (meta.org || meta.dept ? '   |   ' : '') + (meta.title || '')));
        f.appendChild(el('span', null, String(idx + 1).padStart(2, '0')));
        inner.appendChild(f);
      }
      slide.appendChild(inner);
      root.appendChild(slide);
    });
    return { slides: slides.length };
  }

  /* ------------------------------------------------------------------ XLSX */
  function renderXlsx(root, model) {
    var sheets = global.OOXMLXlsx.plan(model);
    var tabs = el('div', 'sheet-tabs');
    var panel = el('div');
    var current = 0;

    function draw(idx) {
      current = idx;
      Array.prototype.forEach.call(tabs.children, function (b, i) { b.classList.toggle('is-on', i === idx); });
      panel.innerHTML = '';
      var s = sheets[idx];
      var head = el('div', 'sheet-head');
      head.appendChild(el('h3', null, s.title || s.name));
      if (s.note) head.appendChild(el('p', null, s.note));
      panel.appendChild(head);

      var scroll = el('div', 'grid-scroll');
      var t = el('table', 'grid');
      var thead = el('thead');
      var trh = el('tr');
      trh.appendChild(el('th', 'rownum', ''));
      (s.columns || []).forEach(function (c) {
        var th = el('th', null, c.label);
        if (isNumCol(c)) th.style.textAlign = 'right';
        trh.appendChild(th);
      });
      thead.appendChild(trh);
      t.appendChild(thead);
      var tbody = el('tbody');
      (s.rows || []).slice(0, 300).forEach(function (row, ri) {
        var isTotal = s.totalRow && ri === s.rows.length - 1;
        var tr = el('tr', isTotal ? 'total' : null);
        tr.appendChild(el('td', 'rownum', String(ri + 1)));
        (s.columns || []).forEach(function (c, ci) {
          tr.appendChild(el('td', isNumCol(c) ? 'num' : null, fmtCell(row[ci], c.type)));
        });
        tbody.appendChild(tr);
      });
      t.appendChild(tbody);
      scroll.appendChild(t);
      panel.appendChild(scroll);

      if (s.chart) {
        var cb = chartBlock({ columns: s.columns, rows: s.rows, totalRow: s.totalRow }, s.chart);
        if (cb) { cb.classList.add('sheet-chart'); panel.appendChild(cb); }
      }
      var foot = el('div', 'sheet-foot');
      foot.appendChild(el('span', null, '머리행 고정'));
      foot.appendChild(el('span', null, '자동 필터'));
      foot.appendChild(el('span', null, (s.rows || []).length + '행 · ' + (s.columns || []).length + '열'));
      panel.appendChild(foot);
    }

    var wrap = el('div', 'sheet');
    sheets.forEach(function (s, i) {
      var b = el('button', 'sheet-tab', s.name);
      b.type = 'button';
      b.addEventListener('click', function () { draw(i); });
      tabs.appendChild(b);
    });
    wrap.appendChild(tabs);
    wrap.appendChild(panel);
    root.appendChild(wrap);
    draw(0);
    return { sheets: sheets.length };
  }

  /* ------------------------------------------------------------- 애니메이션 */
  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function createCursor() {
    var c = el('div', 'cursor');
    c.innerHTML = '<div class="ripple"></div><svg width="22" height="26" viewBox="0 0 22 26"><path d="M2 2l16 9-7 1.6L8 21 2 2z" fill="#16181C" stroke="#fff" stroke-width="1.4" stroke-linejoin="round"/></svg>';
    document.body.appendChild(c);
    return c;
  }

  async function moveTo(cursor, el2, ms) {
    var r = el2.getBoundingClientRect();
    var x = Math.min(window.innerWidth - 24, Math.max(8, r.left + Math.min(60, r.width / 2)));
    var y = Math.min(window.innerHeight - 24, Math.max(8, r.top + 16));
    cursor.style.transition = 'transform ' + Math.round(ms) + 'ms cubic-bezier(.33,.02,.2,1)';
    cursor.style.transform = 'translate(' + Math.round(x) + 'px,' + Math.round(y) + 'px)';
    await sleep(ms + 30);
  }

  async function typeText(node, text, budget, state) {
    var full = String(text || '');
    if (!full) return;
    node.textContent = '';
    node.classList.add('typing');
    var per = Math.max(14, budget / Math.max(1, full.length));
    var typoAt = Math.min(full.length - 1, Math.max(2, Math.floor(full.length * 0.54)));
    for (var i = 0; i < full.length; i++) {
      if (state.skip) break;
      node.textContent = full.slice(0, i + 1);
      if (i === typoAt) {
        var wrong = /[가-힣]/.test(full[i]) ? 'ㅁ' : 'x';
        node.textContent = full.slice(0, i + 1) + wrong;
        await sleep(per * 4);
        node.textContent = full.slice(0, i + 1);
        await sleep(per * 2);
      } else {
        await sleep(per * (0.55 + Math.random() * 0.95));
      }
    }
    node.textContent = full;
    node.classList.remove('typing');
  }

  async function playAnimation(root, opts) {
    opts = opts || {};
    var state = { skip: false };
    var reduce = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    if (opts.skip || reduce) { finish(); opts.onDone && opts.onDone(); return; }

    var items = Array.prototype.slice.call(root.querySelectorAll('[data-anim]'));
    if (!items.length) { opts.onDone && opts.onDone(); return; }

    var totalBudget = BASE_MS * (opts.speed || 1) / ANIM_SPEED;
    var weights = items.map(function (n) {
      var k = n.dataset.anim;
      if (k === 'type') return 2.6 + Math.min(3.2, (n.textContent || '').length * 0.045);
      if (k === 'page') return 0.9;
      if (k === 'chart') return 2.4;
      if (k === 'cell') return 0.28;
      return 0.75;
    });
    var sum = weights.reduce(function (a, b) { return a + b; }, 0) || 1;
    var unit = totalBudget / sum;

    var t0 = performance.now();
    var deadline = t0 + totalBudget * 1.02;
    var cursor = createCursor();
    var skipBtn = el('button', 'btn ghost skip-anim', '바로 완성 보기');
    skipBtn.type = 'button';
    skipBtn.addEventListener('click', function () { state.skip = true; });
    document.body.appendChild(skipBtn);

    var original = items.map(function (n) { return n.textContent; });
    /* 초기 숨김 */
    items.forEach(function (n) {
      if (n.dataset.anim === 'type') { n.textContent = ''; n.classList.add('anim-hide'); }
      else if (n.dataset.anim === 'cell') { n.classList.add('anim-cell'); }
      else if (n.dataset.anim === 'bar') { n.classList.add('anim-bar'); }
      else if (n.dataset.anim === 'page') { /* 페이지는 그대로 */ }
      else n.classList.add('anim-hide');
    });

    var firstType = items.filter(function (n) { return n.dataset.anim === 'type'; })[0] || items[0];
    await moveTo(cursor, firstType, 520);
    cursor.classList.add('click');
    await sleep(220);
    cursor.classList.remove('click');

    for (var i = 0; i < items.length; i++) {
      if (state.skip || performance.now() > deadline) break;
      var node = items[i];
      var kind = node.dataset.anim;
      var w = unit * weights[i];
      if (kind === 'page') {
        node.scrollIntoView({ behavior: 'smooth', block: 'start' });
        await sleep(Math.min(180, w));
      } else if (kind === 'type') {
        node.classList.remove('anim-hide');
        node.style.minHeight = '1.2em';
        await typeText(node, original[i], Math.min(2400, Math.max(260, w)), state);
        await sleep(40);
      } else if (kind === 'cell') {
        node.classList.add('in');
        await sleep(Math.min(70, w));
      } else if (kind === 'bar') {
        await sleep(Math.min(120, w));
        node.classList.add('in');
      } else if (kind === 'chart') {
        await sleep(120);
        Array.prototype.forEach.call(root.querySelectorAll('.ch-bar'), function (b) { b.classList.add('in'); });
        await sleep(Math.min(320, w));
      } else {
        node.classList.remove('anim-hide');
        node.classList.add('in');
        await sleep(Math.min(80, w));
      }
    }

    finish();
    opts.onDone && opts.onDone();

    function finish() {
      items.forEach(function (n, idx) {
        if (n.dataset.anim === 'type') n.textContent = original[idx];
      });
      Array.prototype.forEach.call(root.querySelectorAll('[data-anim]'), function (n) {
        n.classList.remove('anim-hide', 'anim-cell', 'anim-bar', 'typing', 'in');
        n.style.minHeight = '';
      });
      if (cursor && cursor.parentNode) cursor.parentNode.removeChild(cursor);
      if (skipBtn && skipBtn.parentNode) skipBtn.parentNode.removeChild(skipBtn);
      window.__animMs = Math.round(performance.now() - t0);
      window.__animEnded = Date.now();
    }
  }

  P.render = function (root, model, opts) {
    opts = opts || {};
    root.innerHTML = '';
    var info = { pages: 0, slides: 0, sheets: 0 };
    if (model.type === 'pptx') info = renderPptx(root, model);
    else if (model.type === 'xlsx') info = renderXlsx(root, model);
    else info = renderDocx(root, model);

    if (opts.animate) {
      playAnimation(root, { speed: opts.speed, skip: opts.skipAnim, onDone: opts.onDone });
    }
    return info;
  };

  P.ANIM_SPEED = ANIM_SPEED;
  P.BASE_MS = BASE_MS;
  global.Preview = P;
})(typeof window !== 'undefined' ? window : globalThis);
