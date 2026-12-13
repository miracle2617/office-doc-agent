/* ==========================================================================
   오피스 문서 에이전트 · model.js
   문서 모델 정규화·산술 검증·자료 조사·프롬프트·템플릿 초안
   ========================================================================== */
(function (global) {
  'use strict';
  var O = global.OOXML;

  var M = {};

  /* ------------------------------------------------------------ 종류 자동 판별 */
  var KEYWORDS = {
    pptx: ['피피티', '피피티로', 'ppt', '파워포인트', 'powerpoint', '슬라이드', '발표자료', '발표 자료', '프레젠테이션', 'presentation', '제안서 발표'],
    xlsx: ['엑셀', 'excel', '스프레드시트', '시트', '정산', '정산표', '예산표', '집행표', '데이터표', '명세서', '내역서', '원가표', '매출표', '통계표'],
    docx: ['워드', 'word', '문서로', '보고서', '회의록', '한글파일', '공문', '계획서', '기획서', '요약문', '이력서', '안내문']
  };

  M.detectType = function (text) {
    var t = String(text || '').toLowerCase();
    if (!t.trim()) return null;
    var scores = { docx: 0, pptx: 0, xlsx: 0 };
    Object.keys(KEYWORDS).forEach(function (type) {
      KEYWORDS[type].forEach(function (k) {
        if (t.indexOf(k) >= 0) scores[type] += k.length >= 3 ? 2 : 1;
      });
    });
    var best = null, bestScore = 0;
    Object.keys(scores).forEach(function (k) {
      if (scores[k] > bestScore) { best = k; bestScore = scores[k]; }
    });
    /* '헤더' 같은 우연한 부분 일치 방지: 최소 점수 */
    return bestScore >= 1 ? best : null;
  };

  M.TYPE_LABEL = { docx: '워드', pptx: '피피티', xlsx: '엑셀' };
  M.TYPE_MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  };

  /* ---------------------------------------------------------------- 정리 */
  function clean(s) {
    return String(s === null || s === undefined ? '' : s)
      .replace(/^#{1,6}\s*/, '')
      .replace(/^\s*(?:[-*•·▪]|\d{1,2}[.)])\s+/, '')
      .replace(/\*\*/g, '')
      .replace(/`/g, '')
      .replace(/\s+/g, ' ')
      .trim();
  }
  M.clean = clean;

  function strArray(v, max) {
    if (v === null || v === undefined) return [];
    if (!Array.isArray(v)) v = String(v).split(/\n+/);
    return v.map(clean).filter(function (s) { return s.length > 0; }).slice(0, max || 40);
  }


  function isTotalRow(row) {
    var first = String((row && row[0]) || '').trim();
    return /^(합계|총계|소계|계|total|sum)$/i.test(first) || /합계|총계|소계/.test(first);
  }

  function ensureTotalRow(rows, cols) {
    if (!rows || rows.length < 2) return rows;
    if (isTotalRow(rows[rows.length - 1])) return rows;
    var blank = ['합계'];
    for (var i = 1; i < cols.length; i++) blank.push('');
    rows.push(blank);
    return rows;
  }

  M.normalize = function (raw, ctx) {
    ctx = ctx || {};
    raw = raw || {};
    var type = raw.type || ctx.type || 'docx';
    var meta = raw.meta || {};
    var model = {
      v: 1,
      type: type,
      meta: {
        title: clean(meta.title || raw.title || ctx.title || '제목 없는 문서').slice(0, 120),
        subtitle: clean(meta.subtitle || raw.subtitle || '').slice(0, 200),
        org: clean(meta.org || ctx.org || ''),
        dept: clean(meta.dept || ctx.dept || ''),
        author: clean(meta.author || ctx.author || ''),
        date: clean(meta.date || O.todayLabel()),
        purposeLabel: clean(meta.purpose || raw.purpose || ctx.purposeLabel || '보고서'),
        confidential: clean(meta.confidential || ''),
        docCode: clean(meta.docCode || '')
      },
      summary: strArray(raw.summary, 8),
      sections: [],
      sheets: [],
      closing: {
        title: clean((raw.closing && raw.closing.title) || '감사합니다'),
        bullets: strArray((raw.closing && raw.closing.bullets) || [], 5)
      },
      sources: [],
      claims: [],
      research: ctx.research || null,
      verification: null,
      generatedAt: new Date().toISOString()
    };

    /* 섹션 */
    (raw.sections || []).forEach(function (s, i) {
      if (!s) return;
      var table = normalizeTable(s.table);
      var sec = {
        heading: clean(s.heading || s.title || ('섹션 ' + (i + 1))),
        lead: clean(s.lead || s.summary || ''),
        paragraphs: strArray(s.paragraphs || s.body, 6),
        bullets: strArray(s.bullets || s.points, 14),
        note: clean(s.note || ''),
        table: table
      };
      if (!sec.bullets.length && !sec.paragraphs.length && !table && !sec.lead) return;
      model.sections.push(sec);
    });
    if (!model.sections.length && type !== 'xlsx') {
      model.sections.push({ heading: '개요', lead: '', paragraphs: model.summary.slice(0, 3), bullets: [], note: '', table: null });
    }

    /* 시트 */
    (raw.sheets || []).forEach(function (s, i) {
      if (!s) return;
      var cols = normalizeColumns(s.columns);
      var rows = normalizeRows(s.rows, cols);
      if (!cols.length) return;
      var sheetTotal = s.totalRow !== false && rows.length > 1;
      if (sheetTotal) rows = ensureTotalRow(rows, cols);
      model.sheets.push({
        name: clean(s.name || s.sheet || ('시트' + (i + 1))).slice(0, 24),
        title: clean(s.title || ''),
        note: clean(s.note || ''),
        columns: cols,
        rows: rows,
        totalRow: sheetTotal,
        totalLabel: clean(s.totalLabel || '합계'),
        chart: s.chart ? { type: s.chart.type || 'column', title: clean(s.chart.title || '') } : null
      });
    });
    if (type === 'xlsx' && !model.sheets.length) {
      model.sheets = M.deriveSheets(model);
    }

    /* 출처 */
    var seen = {};
    (raw.sources || ctx.sources || []).forEach(function (s) {
      if (!s || !s.url) return;
      var url = String(s.url).trim();
      if (!/^https?:\/\//i.test(url) || seen[url]) return;
      seen[url] = true;
      var domain = '';
      try { domain = new URL(url).hostname.replace(/^www\./, ''); } catch (e) { domain = ''; }
      model.sources.push({
        n: model.sources.length + 1,
        title: clean(s.title || domain || url).slice(0, 160),
        url: url,
        domain: domain,
        date: clean(s.date || s.published || O.isoDate()),
        snippet: clean(s.snippet || '').slice(0, 220)
      });
    });
    if (model.sources.length > 16) model.sources = model.sources.slice(0, 16);

    /* 주장·검증 */
    model.claims = normalizeClaims(raw.claims, model.sources.length);

    /* 수치 산술 검증 */
    var checked = M.arithmetic(model);
    model = checked.model;
    model.verification = {
      summary: summarizeClaims(model.claims),
      arithmetic: checked.checks,
      hasSources: model.sources.length > 0
    };
    return model;
  };

  function normalizeColumns(cols) {
    if (!Array.isArray(cols)) return [];
    return cols.map(function (c, i) {
      if (typeof c === 'string') return { label: c, type: 'text' };
      c = c || {};
      var type = String(c.type || 'text').toLowerCase();
      if (['num', 'number', '숫자'].indexOf(type) >= 0) type = 'num';
      if (['money', 'currency', '금액'].indexOf(type) >= 0) type = 'money';
      if (['pct', 'percent', 'ratio', '비율', '퍼센트'].indexOf(type) >= 0) type = 'pct';
      if (['date', '날짜'].indexOf(type) >= 0) type = 'date';
      if (['num', 'money', 'pct', 'date'].indexOf(type) < 0) type = 'text';
      var col = { label: clean(c.label || c.name || ('열' + (i + 1))), type: type };
      if (c.formula && c.formula.num && c.formula.den) {
        col.formula = { num: String(c.formula.num).toUpperCase(), den: String(c.formula.den).toUpperCase() };
        if (c.formula.op === 'mul') col.formula.op = 'mul';
      }
      if (c.width) col.width = O.clamp(Number(c.width) || 0, 8, 60);
      return col;
    }).filter(function (c) { return c.label; });
  }

  function normalizeRows(rows, cols) {
    if (!Array.isArray(rows)) return [];
    return rows.filter(function (r) { return Array.isArray(r); }).map(function (r) {
      var out = [];
      for (var i = 0; i < cols.length; i++) {
        var v = r[i];
        if (v && typeof v === 'object') v = v.value !== undefined ? v.value : JSON.stringify(v);
        if (cols[i].type === 'num' || cols[i].type === 'money') {
          var n = O.toNumber(v);
          out.push(n === null ? (v === undefined ? '' : v) : n);
        } else if (cols[i].type === 'pct') {
          var p = O.toNumber(v);
          out.push(p === null ? (v === undefined ? '' : v) : p);
        } else {
          out.push(v === undefined || v === null ? '' : String(v));
        }
      }
      return out;
    });
  }

  function normalizeTable(t) {
    if (!t || !t.columns || !t.rows) return null;
    var cols = normalizeColumns(t.columns);
    var rows = normalizeRows(t.rows, cols);
    if (!cols.length || !rows.length) return null;
    var totalRow = t.totalRow === true && rows.length > 2;
    if (totalRow) rows = ensureTotalRow(rows, cols);
    return {
      caption: clean(t.caption || ''),
      columns: cols,
      rows: rows,
      totalRow: totalRow,
      chart: t.chart ? { type: String(t.chart.type || 'column'), title: clean(t.chart.title || '') } : null
    };
  }

  function normalizeClaims(raw, sourceCount) {
    if (!Array.isArray(raw)) return [];
    var ok = { verified: 'verified', 'single-source': 'single', single: 'single', conflict: 'conflict', unverified: 'unverified', unchecked: 'unverified' };
    return raw.map(function (c, i) {
      if (!c) return null;
      var status = ok[String(c.status || 'unverified').toLowerCase()] || 'unverified';
      var ids = Array.isArray(c.sourceIds) ? c.sourceIds.map(Number).filter(function (n) { return n >= 1 && n <= sourceCount; }) : [];
      return {
        id: i + 1,
        text: clean(c.text || c.claim || '').slice(0, 240),
        status: status,
        sources: ids,
        note: clean(c.note || '').slice(0, 200),
        checkedAt: clean(c.checkedAt || O.isoDate())
      };
    }).filter(function (c) { return c && c.text; }).slice(0, 20);
  }

  function summarizeClaims(claims) {
    var s = { verified: 0, single: 0, conflict: 0, unverified: 0, total: claims.length };
    (claims || []).forEach(function (c) { if (s[c.status] !== undefined) s[c.status]++; });
    return s;
  }

  /* ------------------------------------------------------------ 산술 검증
     표의 합계·비율은 AI 문장을 믿지 않고 코드로 다시 계산한다. */
  M.arithmetic = function (model) {
    var checks = [];
    function checkTable(table, label) {
      if (!table || !table.columns) return;
      var cols = table.columns;
      var rows = table.rows || [];
      if (!rows.length) return;

      /* 합계행이 있으면 각 숫자 열의 합을 재계산해 맞춘다 */
      if (table.totalRow && rows.length > 1 && isTotalRow(rows[rows.length - 1])) {
        var total = rows[rows.length - 1];
        var data = rows.slice(0, -1);
        cols.forEach(function (c, ci) {
          if (c.type !== 'num' && c.type !== 'money' && c.type !== 'pct') return;
          if (c.type === 'pct') return;
          var sum = 0, any = false;
          data.forEach(function (r) {
            var n = O.toNumber(r[ci]);
            if (n !== null) { sum += n; any = true; }
          });
          if (!any) return;
          var given = O.toNumber(total[ci]);
          var ok = given !== null && Math.abs(given - sum) <= Math.max(1, Math.abs(sum) * 0.005);
          checks.push({
            table: label, column: c.label,
            kind: 'sum', expected: Math.round(sum * 100) / 100, actual: given,
            ok: ok, fixed: !ok
          });
          if (!ok) total[ci] = Math.round(sum * 100) / 100;
        });
        /* '합계' 라벨이 비어 있으면 채운다 */
        if (!String(total[0] || '').trim()) total[0] = '합계';
      }

      /* 비율 열: 분자/분모가 있으면 재계산 */
      cols.forEach(function (c, ci) {
        if (!c.formula) return;
        var numIdx = letterIndex(c.formula.num), denIdx = letterIndex(c.formula.den);
        rows.forEach(function (r, ri) {
          if (table.totalRow && ri === rows.length - 1) return;
          var nv = O.toNumber(r[numIdx]), dv = O.toNumber(r[denIdx]);
          if (nv === null || !dv) return;
          var ratio = nv / dv;
          var given = O.toNumber(r[ci]);
          var givenRatio = given === null ? null : (Math.abs(given) >= 1 ? given / 100 : given);
          if (givenRatio === null || Math.abs(givenRatio - ratio) > 0.005) {
            r[ci] = Math.round(ratio * 10000) / 10000;
            checks.push({ table: label, column: c.label, kind: 'ratio', expected: r[ci], actual: given, ok: false, fixed: true });
          }
        });
      });
    }

    (model.sections || []).forEach(function (s) { checkTable(s.table, s.heading); });
    (model.sheets || []).forEach(function (s) { checkTable(s, s.title || s.name); });
    return { model: model, checks: checks };
  };

  function letterIndex(letter) {
    var n = 0;
    for (var i = 0; i < letter.length; i++) n = n * 26 + (letter.charCodeAt(i) - 64);
    return n - 1;
  }

  /* ------------------------------------------------- 문서 → 시트(다른 형식 내보내기) */
  M.deriveSheets = function (model) {
    var sheets = [];
    var sections = model.sections || [];

    /* 개요 시트 */
    var overview = { name: '개요', title: model.meta.title, note: model.meta.subtitle || '', columns: [{ label: '구분', type: 'text', width: 16 }, { label: '내용', type: 'text', width: 90 }], rows: [], totalRow: false };
    if ((model.summary || []).length) {
      model.summary.forEach(function (s, i) { overview.rows.push(['요약 ' + (i + 1), s]); });
    }
    sections.forEach(function (sec, i) {
      if (sec.heading) overview.rows.push(['섹션 ' + (i + 1), sec.heading + (sec.lead ? ' — ' + sec.lead : '')]);
      (sec.bullets || []).slice(0, 4).forEach(function (b) { overview.rows.push(['', b]); });
    });
    if (overview.rows.length) sheets.push(overview);

    /* 표가 있는 섹션 → 시트 */
    sections.forEach(function (sec) {
      if (!sec.table) return;
      sheets.push({
        name: String(sec.heading || '데이터').slice(0, 22),
        title: sec.table.caption || sec.heading,
        note: sec.lead || '',
        columns: sec.table.columns,
        rows: sec.table.rows,
        totalRow: false
      });
    });

    if (!sheets.length) {
      sheets.push({
        name: '문서', title: model.meta.title, note: '',
        columns: [{ label: '항목', type: 'text' }, { label: '내용', type: 'text' }],
        rows: sections.map(function (s) { return [s.heading, (s.bullets || []).join(' / ')]; })
      });
    }
    return sheets;
  };

  /* ------------------------------------------------------------- 검증 요약 문구 */
  M.verificationLine = function (v) {
    if (!v) return '';
    if (!v.hasSources) return '자료 조사 없이 작성 — 수치 검증 미실시';
    var s = v.summary || {};
    return '검증 요약: 확인 ' + (s.verified || 0) + '건 · 단일 출처 ' + (s.single || 0) +
      '건 · 불일치 ' + (s.conflict || 0) + '건 · 미확인 ' + (s.unverified || 0) + '건';
  };

  /* ------------------------------------------------------------- 프롬프트 */

  var SKELETON = {
    docx: {
      report: '1. 개요 / 2. 배경·시장 분석 / 3. 추진 내용 / 4. 일정·예산 / 5. 기대효과·리스크 (참고 자료는 앱이 자동으로 붙임)',
      minutes: '1. 회의 개요 / 2. 안건별 논의 / 3. 결정사항 / 4. 후속조치(담당·기한)',
      proposal: '1. 제안 배경 / 2. 문제 정의 / 3. 제안 내용 / 4. 기대효과 / 5. 일정·비용 / 6. 리스크·대응',
      plan: '1. 개요 / 2. 배경·시장 분석 / 3. 추진 내용 / 4. 일정·예산 / 5. 기대효과·리스크',
      budget: '1. 개요 / 2. 집행 내역 / 3. 분석 / 4. 정산 요약'
    },
    pptx: {
      report: '③요약 ④현황 ⑤분석 ⑥개선안 ⑦실행 계획 ⑧기대효과 (표지·목차·참고 자료는 앱이 자동 생성)',
      minutes: '③회의 개요 ④안건별 논의 ⑤결정사항 ⑥후속조치',
      proposal: '③시장·환경 배경 ④기획 목표(KPI 표) ⑤추진 계획 ⑥일정 ⑦예산(합계 수식) ⑧기대효과 ⑨리스크·대응',
      plan: '③시장·환경 배경 ④기획 목표(KPI 표) ⑤추진 계획 ⑥일정 ⑦예산(합계 수식) ⑧기대효과 ⑨리스크·대응',
      budget: '③예산 개요 ④항목별 예산 ⑤집행 계획 ⑥리스크·대응'
    },
    xlsx: {
      report: '시트 2~3개: 요약 / 데이터 / (필요 시) 분석',
      minutes: '시트 2차: 안건 / 결정사항·후속조치',
      proposal: '시트 2~3개: 요약 / 상세 / 근거',
      plan: '시트 2~3개: 요약 / 상세 / 근거',
      budget: '시트 2~3개: 요약 / 상세 / 근거'
    }
  };

  var PURPOSE_HINT = {
    report: '논리적 흐름(현황-분석-대안-결론)과 근거 중심',
    minutes: '일시·참석·안건·결정사항·후속조치(담당·기한) 중심',
    proposal: '문제-제안-기대효과-일정-비용 중심, 설득력 있는 톤',
    plan: '목표-전략-실행과제-일정-리스크 중심',
    budget: '항목·단위·수량·단가·금액·비중 중심, 숫자 정합성 최우선'
  };

  M.systemPrompt = function () {
    return [
      '당신은 한국 기업에서 15년 일한 문서 전문가다. 임원 보고와 실무 문서를 모두 써 왔다.',
      '주어진 자료와 요청만으로 회사에서 바로 쓰는 문서를 만든다.',
      '규칙:',
      '1) 출력은 오직 JSON 하나. 코드블록·설명·머리말 금지.',
      '2) 확인되지 않은 수치를 지어내지 않는다. 자료에 없으면 생략하거나 문장에 "추정"이라고 쓴다.',
      '3) 자료의 사실을 인용하면 문장 끝에 [n] 형식으로 출처 번호를 붙인다. 번호는 제공된 자료 번호만 쓴다.',
      '4) 문장은 간결한 업무 문체. "~합니다" 체. 감탄·수사 금지.',
      '5) 표의 열 수와 행 값 개수를 반드시 일치시킨다. 숫자 열 type은 num/money/pct 중 하나.',
      '6) 합계행(totalRow)을 쓰는 표는 마지막 행에 실제 합계 값을 넣는다.',
      '7) 두 수치의 비율 열은 formula:{"num":"B","den":"C"}로 분자·분모 열을 지정한다.',
      '8) 차트가 어울리는 표에는 chart:{"type":"column|bar|line|pie"}를 넣는다.'
    ].join('\n');
  };

  M.draftPrompt = function (input, research) {
    var type = input.type;
    var lengthMap = {
      docx: { short: '섹션 3개, 전체 1~2장', normal: '섹션 4~5개, 전체 3~5장', long: '섹션 6~8개, 전체 8장 이상' },
      pptx: { short: '본문 섹션 4개(총 6~7장)', normal: '본문 섹션 6개(총 9~11장)', long: '본문 섹션 8~10개(총 13~16장)' },
      xlsx: { short: '시트 1~2개, 각 8~12행', normal: '시트 2~3개, 각 12~20행', long: '시트 3개, 각 20~35행' }
    };
    var base = [
      '[요청] ' + input.prompt,
      '[문서 종류] ' + M.TYPE_LABEL[type] + (type === 'pptx' ? ' (16:9 발표 자료)' : type === 'xlsx' ? ' (스프레드시트)' : ' (A4 업무 문서)'),
      '[목적] ' + input.purposeLabel + (input.purposeCustom ? ' (사용자 직접 입력)' : ' — ' + (PURPOSE_HINT[input.purpose] || '업무 문서')),
      '[톤] ' + input.toneLabel,
      '[분량] ' + (input.lengthCustom || lengthMap[type][input.length] || lengthMap[type].normal),
      '[작성일] ' + (input.date || O.todayLabel()),
      '[조직] ' + [input.org, input.dept, input.author].filter(Boolean).join(' · ')
    ];

    var skel = (SKELETON[type] || {})[input.purpose];
    if (input.purposeCustom || !skel) {
      base.push('[문서 골격] 정해진 골격이 없는 목적이다. 이 목적에 맞는 목차(섹션 5~7개)를 스스로 설계하고, 그 목차를 sections의 heading으로 그대로 사용해 내용을 채운다. 목차를 비워 두지 않는다. 사용자가 프롬프트에서 목차를 지정하면 그쪽을 우선한다.');
    } else {
      base.push('[문서 골격] 아래 순서와 항목으로 섹션을 구성한다. 임의로 바꾸지 않는다. 사용자가 프롬프트에서 목차를 지정하면 그쪽을 우선한다.\n' + skel);
    }

    if (input.attachmentDigest) {
      base.push('[첨부 자료] 사용자가 올린 자료다. 내용·수치를 우선 반영하고, 첨부에서 온 사실은 출처 번호 대신 "(첨부: 파일명)"으로 표시한다. 웹 자료와 값이 다르면 첨부를 우선하되 차이를 문장에 남긴다.\n' + input.attachmentDigest);
    }

    if (research && research.digest) {
      base.push('[조사 자료] 아래 번호를 인용에 사용한다.\n' + research.digest);
    } else {
      base.push('[조사 자료] 없음. 수치를 지어내지 말고, 필요한 수치는 "추정"으로 표시하거나 빼라.');
    }

    if (type === 'docx') {
      base.push('[출력 JSON 스키마]' + JSON.stringify({
        meta: { title: '문서 제목', subtitle: '한 줄 부제', purpose: input.purposeLabel },
        summary: ['핵심 요약 3~5개'],
        sections: [{
          heading: '섹션 제목', lead: '섹션 도입 한두 문장',
          paragraphs: ['본문 문단 1~3개. 필요하면 [1] 표기'],
          bullets: ['핵심 불릿 3~6개'],
          table: { caption: '표 제목', columns: [{ label: '구분', type: 'text' }, { label: '금액', type: 'money' }], rows: [['A', 1200]], totalRow: true, chart: { type: 'column' } },
          note: '필요할 때만 각주성 문장'
        }],
        claims: [{ text: '검증이 필요한 핵심 수치·사실', sourceIds: [1, 2] }],
        closing: { title: '맺음말 제목', bullets: ['다음 단계'] }
      }, null, 0));
    } else if (type === 'pptx') {
      base.push('[출력 JSON 스키마]' + JSON.stringify({
        meta: { title: '표지 제목', subtitle: '부제', purpose: input.purposeLabel },
        summary: ['발표 핵심 메시지 3개'],
        sections: [{
          heading: '슬라이드 제목', lead: '한 줄 요약',
          bullets: ['슬라이드 본문 불릿 3~5개, 각 40자 이내'],
          table: { caption: '표 제목', columns: [{ label: '구분', type: 'text' }, { label: '수치', type: 'num' }], rows: [['A', 10]], chart: { type: 'column' } }
        }],
        claims: [{ text: '검증이 필요한 핵심 수치·사실', sourceIds: [1] }],
        closing: { title: '감사합니다', bullets: ['다음 단계 1~3개'] }
      }, null, 0));
      base.push('슬라이드는 한 장에 한 메시지. 불릿은 짧게, 표는 6행 이내 권장.');
    } else {
      base.push('[출력 JSON 스키마]' + JSON.stringify({
        meta: { title: '통합 문서 제목', subtitle: '설명' },
        summary: ['시트 구성 요약'],
        sheets: [{
          name: '시트 이름', title: '시트 제목', note: '단위·기준일 등',
          columns: [{ label: '구분', type: 'text' }, { label: '수량', type: 'num' }, { label: '단가', type: 'money' }, { label: '금액', type: 'money', formula: { num: 'B', den: 'C', op: 'mul' } }],
          rows: [['항목', 1, 1000, 1000]],
          totalRow: true, totalLabel: '합계',
          chart: { type: 'column', title: '차트 제목' }
        }],
        claims: [{ text: '검증이 필요한 핵심 수치', sourceIds: [1] }]
      }, null, 0));
      base.push("금액=수량×단가처럼 계산 가능한 열은 formula:{num:'B',den:'C',op:'mul'}로 지정하라(수식으로 들어간다). 비율·달성률 열은 formula:{num:'B',den:'A'}처럼 분자/분모 열을 지정하라. 총 12~24행.");
      base.push('시트는 1~3개. 첫 시트는 핵심 표, 필요하면 두 번째에 요약·월별 추이.');
    }

    base.push('[검증용 claims] 본문에서 숫자·사실로 단정한 핵심 주장 5~10개를 claims에 적고, 근거 자료 번호를 sourceIds에 넣는다. 자료가 없으면 sourceIds는 [].');
    return base.join('\n\n');
  };

  M.verifyPrompt = function (claims, research) {
    return [
      '[검증 대상 주장]',
      JSON.stringify(claims.map(function (c) { return { i: c.id, text: c.text, sourceIds: c.sources }; }), null, 0),
      '',
      '[조사 자료]',
      (research && research.digest) || '(없음)',
      '',
      '[지시]',
      '각 주장을 아래 기준으로 판정한다.',
      'a) 제시된 출처가 실제로 그 내용을 뒷받침하는가',
      'b) 최소 2개의 독립 출처로 확인되는가',
      'c) 기준일 대비 최신인가 (오래된 수치면 note에 기준일 명시)',
      '판정 라벨: verified(2개 이상 출처가 일치) / single(신뢰할 만한 1개 출처) / conflict(출처 간 값이 다름) / unverified(뒷받침 없음)',
      '충돌이면 문서에 쓸 문장에 양쪽 값을 함께 적는다. 예: "A는 12.3%[1], B는 11.8%[2]로 기관별 차이가 있다."',
      '절대 새로운 수치를 만들지 않는다.',
      '[출력 JSON] {"claims":[{"i":1,"status":"verified","sourceIds":[1,2],"note":"","conflict":"양쪽 값 요약"}]} — JSON만.'
    ].join('\n');
  };

  /* ------------------------------------------------------------- JSON 파싱 */
  M.parseJson = function (text) {
    if (!text) return null;
    var s = String(text).trim();
    s = s.replace(/^```(?:json)?/i, '').replace(/```$/i, '').trim();
    var start = s.indexOf('{');
    var end = s.lastIndexOf('}');
    if (start >= 0 && end > start) s = s.slice(start, end + 1);
    try { return JSON.parse(s); } catch (e) { /* repair */ }
    var repaired = s
      .replace(/,\s*([}\]])/g, '$1')
      .replace(/[\u201C\u201D]/g, '"')
      .replace(/[\u2018\u2019]/g, "'")
      .replace(/,\s*$/, '');
    try { return JSON.parse(repaired); } catch (e2) { return null; }
  };

  /* ------------------------------------------------------------- 템플릿 초안 */
  M.templateDraft = function (input) {
    var prompt = clean(input.prompt) || '새 문서';
    var title = prompt.length > 60 ? prompt.slice(0, 60) : prompt;
    var titleGuess = title.replace(/(만들어\s*줘|작성해\s*줘|써\s*줘|해\s*줘|주세요)$/, '').trim() || title;
    var date = input.date || O.todayLabel();
    var purpose = input.purposeLabel || '보고서';
    var org = input.org || '회사명';
    var author = input.author || '작성자';

    var sections = [
      {
        heading: '개요', lead: '문서의 목적과 범위를 한두 문장으로 정리하는 자리입니다.',
        paragraphs: ['이 문서는 "' + titleGuess + '"와 관련해 ' + purpose + ' 목적으로 작성되었습니다. AI 키를 연결하면 이 자리에 요청하신 내용에 맞는 본문이 채워집니다.'],
        bullets: ['다루는 범위와 독자', '핵심 목적', '기준일과 자료 출처'],
        table: null
      },
      {
        heading: '현황', lead: '현재 상황과 근거 자료를 정리합니다.',
        paragraphs: ['AI 키를 넣으면 조사한 자료를 바탕으로 현황을 정리하고, 확인된 수치에 출처 번호를 붙여 드립니다.'],
        bullets: ['주요 지표 1', '주요 지표 2', '이해관계자 의견'],
        table: {
          caption: '현황 요약(예시)',
          columns: [{ label: '구분', type: 'text' }, { label: '값', type: 'num' }, { label: '비고', type: 'text' }],
          rows: [['항목 A', 120, '예시 값'], ['항목 B', 85, '예시 값'], ['항목 C', 43, '예시 값'], ['합계', 248, '']],
          totalRow: true,
          chart: { type: 'column', title: '항목별 값(예시)' }
        }
      },
      {
        heading: '제안', lead: '실행할 내용과 기대 효과를 정리합니다.',
        paragraphs: ['실행 과제와 일정, 필요한 자원을 구체적으로 적는 자리입니다. AI 키를 연결하면 요청에 맞춰 채워집니다.'],
        bullets: ['실행 과제 1 — 담당·기한', '실행 과제 2 — 담당·기한', '기대 효과와 측정 지표'],
        table: null,
        note: '이 문서는 템플릿 초안입니다. 설정에서 AI 키를 연결하면 실제 내용과 수치로 채워집니다.'
      },
      {
        heading: '일정', lead: '단계별 일정과 후속 조치입니다.',
        paragraphs: [],
        bullets: ['1단계 — 준비', '2단계 — 실행', '3단계 — 점검'],
        table: {
          caption: '일정(예시)',
          columns: [{ label: '단계', type: 'text' }, { label: '기간', type: 'text' }, { label: '산출물', type: 'text' }],
          rows: [['준비', '1주차', '계획서'], ['실행', '2~3주차', '결과물'], ['점검', '4주차', '보고서']],
          totalRow: false,
          chart: null
        }
      }
    ];

    var sheets = [
      {
        name: '정산 내역', title: titleGuess, note: '단위: 원 · 기준일 ' + date,
        columns: [{ label: '항목', type: 'text' }, { label: '수량', type: 'num' }, { label: '단가', type: 'money' }, { label: '금액', type: 'money' }, { label: '비중', type: 'pct' }],
        rows: [
          ['항목 A', 10, 150000, 0, 0],
          ['항목 B', 4, 220000, 0, 0],
          ['항목 C', 2, 95000, 0, 0],
          ['항목 D', 8, 60000, 0, 0]
        ],
        totalRow: true, totalLabel: '합계',
        chart: { type: 'column', title: '항목별 금액(예시)' }
      },
      {
        name: '월별 추이', title: '월별 집행 추이(예시)', note: '단위: 천원',
        columns: [{ label: '월', type: 'text' }, { label: '계획', type: 'money' }, { label: '집행', type: 'money' }, { label: '달성률', type: 'pct' }],
        rows: [['1월', 1000, 940, 0], ['2월', 1000, 1010, 0], ['3월', 1200, 1105, 0]],
        totalRow: true,
        chart: { type: 'line', title: '계획 대비 집행' }
      }
    ];

    var model = {
      meta: {
        title: titleGuess, subtitle: 'AI 키를 연결하면 요청에 맞는 실제 내용으로 채워집니다.',
        org: org, dept: input.dept || '', author: author, date: date,
        purposeLabel: purpose, docCode: 'TEMPLATE'
      },
      summary: ['템플릿 초안으로 생성되었습니다.', '설정에서 API 키를 연결하면 조사·작성·검증까지 자동으로 진행됩니다.', '지금도 파일을 내려받아 회사 양식에 맞게 직접 편집할 수 있습니다.'],
      sections: sections,
      sheets: sheets,
      closing: { title: '감사합니다', bullets: ['AI 키를 연결하면 실제 내용으로 다시 만들 수 있습니다.'] },
      sources: [],
      claims: []
    };

    if (input.type === 'xlsx') {
      model.meta.subtitle = '템플릿 초안 — AI 키를 연결하면 요청에 맞는 표와 수치로 채워집니다.';
      model.sections = [];
    }
    return M.normalize(model, { type: input.type, research: null, purposeLabel: purpose, org: org, author: author });
  };

  global.DocModel = M;
})(typeof window !== 'undefined' ? window : globalThis);
