/* ==========================================================================
   오피스 문서 에이전트 · selfcheck.js
   다운로드 직전 자체 검증.
   · XLSX: 생성된 zip(store)을 풀어 수식 셀의 <f>를 다시 계산하고 <v> 캐시와 비교
   · DOCX/PPTX: 표 구조·빈 제목·숫자 열 오염·단위 표기 점검
   · 공통: 미확인/불일치 검증 라벨 집계
   이 검증은 흔한 오류를 줄이는 장치이며 정확도를 보장하지 않는다.
   ========================================================================== */
(function (global) {
  'use strict';
  var O = global.OOXML;
  var S = {};

  /* ---------------- store-only ZIP 읽기 (우리 라이터는 압축하지 않는다) */
  function unzipStore(buffer) {
    var dv = new DataView(buffer);
    var eocd = -1;
    for (var i = buffer.byteLength - 22; i >= Math.max(0, buffer.byteLength - 66000); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('zip 구조를 찾지 못했습니다');
    var count = dv.getUint16(eocd + 10, true);
    var p = dv.getUint32(eocd + 16, true);
    var out = {};
    for (var k = 0; k < count; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      var comp = dv.getUint32(p + 20, true);
      var nameLen = dv.getUint16(p + 28, true);
      var extraLen = dv.getUint16(p + 30, true);
      var commentLen = dv.getUint16(p + 32, true);
      var local = dv.getUint32(p + 42, true);
      var name = new TextDecoder('utf-8').decode(new Uint8Array(buffer, p + 46, nameLen));
      var ln = dv.getUint16(local + 26, true);
      var le = dv.getUint16(local + 28, true);
      var start = local + 30 + ln + le;
      out[name] = new TextDecoder('utf-8').decode(new Uint8Array(buffer, start, comp));
      p += 46 + nameLen + extraLen + commentLen;
    }
    return out;
  }

  /* ---------------- 수식 평가기: 셀 참조·범위·사칙연산·주요 함수 */
  function refToIdx(ref) {
    var m = /^([A-Z]+)(\d+)$/.exec(ref);
    if (!m) return null;
    var col = 0;
    for (var i = 0; i < m[1].length; i++) col = col * 26 + (m[1].charCodeAt(i) - 64);
    return { c: col - 1, r: parseInt(m[2], 10) - 1 };
  }
  function cellAt(grid, ref) {
    var p = refToIdx(ref);
    if (!p) return 0;
    var v = grid[p.r] && grid[p.r][p.c];
    return typeof v === 'number' && isFinite(v) ? v : 0;
  }
  function rangeVals(grid, a, b) {
    var pa = refToIdx(a), pb = refToIdx(b);
    if (!pa || !pb) return [];
    var out = [];
    for (var r = Math.min(pa.r, pb.r); r <= Math.max(pa.r, pb.r); r++) {
      for (var c = Math.min(pa.c, pb.c); c <= Math.max(pa.c, pb.c); c++) {
        var v = grid[r] && grid[r][c];
        out.push(typeof v === 'number' && isFinite(v) ? v : 0);
      }
    }
    return out;
  }

  function evalFormula(formula, grid) {
    var f = String(formula || '').replace(/^=/, '').trim();
    if (!f) return null;
    /* 함수 호출을 먼저 값으로 치환 */
    var guard = 0;
    while (/[A-Z]+\(/.test(f) && guard++ < 20) {
      f = f.replace(/([A-Z]+)\(([^()]*)\)/g, function (_, fn, args) {
        var parts = args.split(';').join(',').split(',');
        var nums = [];
        var raw = [];
        parts.forEach(function (a) {
          a = a.trim();
          if (/^[A-Z]+\d+:[A-Z]+\d+$/.test(a)) {
            var vals = rangeVals(grid, a.split(':')[0], a.split(':')[1]);
            nums = nums.concat(vals);
            raw.push(vals);
          } else if (/^[A-Z]+\d+$/.test(a)) {
            var v = cellAt(grid, a);
            nums.push(v);
            raw.push([v]);
          } else if (/^-?[\d.]+$/.test(a)) {
            nums.push(parseFloat(a));
            raw.push([parseFloat(a)]);
          }
        });
        var sum = nums.reduce(function (x, y) { return x + y; }, 0);
        switch (fn) {
          case 'SUM': case 'SUBTOTAL': return sum;
          case 'AVERAGE': return nums.length ? sum / nums.length : 0;
          case 'COUNT': return nums.length;
          case 'COUNTA': return nums.length;
          case 'MAX': return nums.length ? Math.max.apply(null, nums) : 0;
          case 'MIN': return nums.length ? Math.min.apply(null, nums) : 0;
          case 'ROUND': {
            var d = nums[1] || 0, p2 = Math.pow(10, d);
            return Math.round(nums[0] * p2) / p2;
          }
          case 'ROUNDUP': {
            var d2 = nums[1] || 0, p3 = Math.pow(10, d2);
            var x = nums[0] * p3;
            return (x >= 0 ? Math.ceil(x) : Math.floor(x)) / p3;
          }
          case 'IF': return nums[0] ? nums[1] : nums[2];
          case 'AND': return nums.every(function (n) { return !!n; }) ? 1 : 0;
          case 'OR': return nums.some(function (n) { return !!n; }) ? 1 : 0;
          default: return sum;
        }
      });
    }
    /* 남은 셀 참조 치환 */
    f = f.replace(/[A-Z]+\d+/g, function (ref) { return String(cellAt(grid, ref)); });
    if (!/^[-+*/(). 0-9eE]+$/.test(f)) return null;
    try {
      /* eslint-disable no-new-func */
      var v = Function('"use strict";return (' + f + ')')();
      return typeof v === 'number' && isFinite(v) ? v : null;
    } catch (e) { return null; }
  }

  /* ---------------- XLSX 검사 */
  function checkXlsx(model, bytes) {
    var res = { formulas: 0, matched: 0, mismatched: [], sheets: 0, charts: 0, cells: 0 };
    var parts;
    try { parts = unzipStore(bytes.buffer ? bytes.buffer : bytes); } catch (e) {
      return { ok: false, error: 'zip을 읽지 못했습니다', ...res };
    }
    var names = Object.keys(parts).filter(function (n) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(n); });
    res.sheets = names.length;
    res.charts = Object.keys(parts).filter(function (n) { return /^xl\/charts\/chart\d+\.xml$/.test(n); }).length;
    names.forEach(function (n) {
      var xml = parts[n];
      var grid = [];
      /* 셀 값 수집 (캐시 값 그대로: 수식 셀의 <v>) */
      var rowRe = /<row[^>]*r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g;
      var m;
      while ((m = rowRe.exec(xml))) {
        var rIdx = parseInt(m[1], 10) - 1;
        grid[rIdx] = grid[rIdx] || [];
        var cellRe = /<c r="([A-Z]+)(\d+)"([^>]*)>([\s\S]*?)<\/c>/g;
        var c;
        while ((c = cellRe.exec(m[2]))) {
          var col = c[1], attrs = c[3], inner = c[4];
          var ci = 0;
          for (var i = 0; i < col.length; i++) ci = ci * 26 + (col.charCodeAt(i) - 64);
          var vMatch = /<v>([^<]*)<\/v>/.exec(inner);
          var num = vMatch ? parseFloat(vMatch[1]) : null;
          grid[rIdx][ci - 1] = (num !== null && isFinite(num)) ? num : undefined;
          res.cells++;
        }
      }
      /* 수식 검사 */
      var fRe = /<c r="([A-Z]+\d+)"[^>]*><f>([^<]*)<\/f>(?:<v>([^<]*)<\/v>)?<\/c>/g;
      var fm;
      while ((fm = fRe.exec(xml))) {
        res.formulas++;
        var ref = fm[1], formula = fm[2], cached = fm[3] === undefined ? null : parseFloat(fm[3]);
        var calc = evalFormula(O.esc ? formula.replace(/&apos;/g, "'").replace(/&quot;/g, '"').replace(/&amp;/g, '&') : formula, grid);
        if (calc === null) { res.mismatched.push({ sheet: n, ref: ref, formula: formula, cached: cached, calc: null, reason: '평가 불가' }); continue; }
        var tol = Math.max(0.01, Math.abs(calc) * 1e-6);
        if (cached === null || Math.abs(calc - cached) > tol) {
          res.mismatched.push({ sheet: n, ref: ref, formula: formula, cached: cached, calc: Math.round(calc * 1000) / 1000 });
        } else {
          res.matched++;
        }
      }
    });
    res.ok = res.mismatched.length === 0 && res.formulas > 0;
    return res;
  }

  /* ---------------- DOCX/PPTX 검사 (모델 기준) */
  function checkTable(table, where, issues) {
    var cols = (table.columns || []);
    if (!cols.length) issues.push({ area: where, msg: '표에 열이 없습니다' });
    cols.forEach(function (c) {
      if (!String(c.label || '').trim()) issues.push({ area: where, msg: '표 머리행에 빈 열 이름이 있습니다' });
    });
    (table.rows || []).forEach(function (r, i) {
      if (r.length !== cols.length) issues.push({ area: where, msg: '행 ' + (i + 1) + '의 값 개수(' + r.length + ')가 열 개수(' + cols.length + ')와 다릅니다' });
      cols.forEach(function (c, ci) {
        var v = r[ci];
        if ((c.type === 'num' || c.type === 'money' || c.type === 'pct') && typeof v === 'string' && v.trim() && O.toNumber(v) === null) {
          issues.push({ area: where, msg: '숫자 열 "' + c.label + '"에 숫자가 아닌 값 "' + v + '"' });
        }
      });
    });
    var moneyCol = cols.filter(function (c) { return c.type === 'money'; });
    if (moneyCol.length) {
      var text = (table.caption || '') + ' ' + (table.note || '');
      if (!/단위|원|천원|만원|백만|억/.test(text)) issues.push({ area: where, msg: '금액 열이 있는데 표에 단위 표기가 없습니다', soft: true });
    }
    return issues;
  }

  function checkDocx(model) {
    var issues = [];
    (model.sections || []).forEach(function (s, i) {
      if (!String(s.heading || '').trim()) issues.push({ area: '섹션 ' + (i + 1), msg: '제목이 비어 있습니다' });
      if (!(s.bullets || []).length && !(s.paragraphs || []).length && !s.table && !s.lead) {
        issues.push({ area: '섹션 ' + (i + 1), msg: '내용이 비어 있습니다' });
      }
      if (s.table) checkTable(s.table, '섹션 ' + (i + 1) + ' 표', issues);
    });
    if (!(model.sections || []).length) issues.push({ area: '문서', msg: '섹션이 없습니다' });
    if (!String(model.meta.title || '').trim()) issues.push({ area: '표지', msg: '제목이 비어 있습니다' });
    return { ok: issues.filter(function (x) { return !x.soft; }).length === 0, issues: issues, tables: (model.sections || []).filter(function (s) { return s.table; }).length };
  }

  function checkPptx(model) {
    var issues = [];
    var p;
    try { p = global.OOXMLPptx.plan(model); } catch (e) { return { ok: false, issues: [{ area: '전체', msg: '슬라이드 계획을 만들지 못했습니다' }], slides: 0 }; }
    p.slides.forEach(function (s, i) {
      if (!String(s.title || '').trim() && s.kind !== 'toc') issues.push({ area: '슬라이드 ' + (i + 1), msg: '제목이 비어 있습니다' });
      if (s.kind === 'content' && !(s.bullets || []).length && !s.table) issues.push({ area: '슬라이드 ' + (i + 1), msg: '본문이 비어 있습니다' });
      if (s.table) checkTable({ columns: s.table.columns, rows: s.table.rows, caption: s.table.caption }, '슬라이드 ' + (i + 1) + ' 표', issues);
      if (s.kind === 'content' && (s.bullets || []).some(function (b) { return String(b).length > 90; })) {
        issues.push({ area: '슬라이드 ' + (i + 1), msg: '불릿이 90자를 넘습니다(발표 가독성)', soft: true });
      }
    });
    return { ok: issues.filter(function (x) { return !x.soft; }).length === 0, issues: issues, slides: p.slides.length, tables: p.slides.filter(function (s) { return s.table; }).length };
  }

  /* ---------------- 공통: 검증 라벨 */
  function labelStats(model) {
    var s = { unverified: 0, conflict: 0, verified: 0, single: 0 };
    (model.claims || []).forEach(function (c) { if (s[c.status] !== undefined) s[c.status]++; });
    return s;
  }

  S.run = function (model, type, bytes) {
    var out = { type: type, issues: [], formulas: 0, matched: 0, mismatched: [], labels: labelStats(model), ok: true };
    try {
      if (type === 'xlsx') {
        var x = checkXlsx(model, bytes);
        out.formulas = x.formulas || 0;
        out.matched = x.matched || 0;
        out.mismatched = x.mismatched || [];
        out.sheets = x.sheets;
        out.charts = x.charts;
        out.cells = x.cells;
        if (x.error) out.issues.push({ area: '파일', msg: x.error });
        (x.mismatched || []).forEach(function (m) {
          out.issues.push({ area: m.sheet.replace(/^xl\/worksheets\//, '') + ' ' + m.ref, msg: '수식 ' + m.formula + ' 재계산 ' + m.calc + ' ≠ 캐시 ' + m.cached });
        });
        if (!out.formulas) out.issues.push({ area: '수식', msg: '수식이 하나도 없습니다', soft: true });
      } else if (type === 'docx') {
        var d = checkDocx(model);
        out.issues = d.issues; out.tables = d.tables;
      } else {
        var pp = checkPptx(model);
        out.issues = pp.issues; out.slides = pp.slides; out.tables = pp.tables;
      }
    } catch (e) {
      out.issues.push({ area: '검증', msg: (e && e.message) || '검증 중 오류' });
    }
    out.hard = out.issues.filter(function (i) { return !i.soft; });
    out.ok = out.hard.length === 0;
    out.checked = type === 'xlsx' ? (out.formulas || 0) : (out.tables || 0) + (out.slides || 0);
    return out;
  };

  global.SelfCheck = S;
})(typeof window !== 'undefined' ? window : globalThis);
