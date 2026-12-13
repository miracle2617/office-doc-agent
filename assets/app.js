/* ==========================================================================
   오피스 문서 에이전트 · app.js
   입력 → (자료 조사) → (작성) → (교차 검증) → 미리보기·연출 → 다운로드
   · 키는 sessionStorage 기본, '이 기기에서 기억하기'를 켤 때만 localStorage
   · 외부 네트워크는 사용자가 지정한 API 제공자에만
   ========================================================================== */
(function () {
  'use strict';
  var O = window.OOXML, M = window.DocModel;
  var $ = function (id) { return document.getElementById(id); };

  var PURPOSE_LABEL = { report: '보고서', minutes: '회의록', proposal: '제안서', plan: '기획안', budget: '정산표' };
  var TONE_LABEL = { formal: '격식 있는 업무 문체', concise: '간결한 개조식', warm: '부드러운 안내 문체' };
  var MIME = {
    docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
    xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  };
  var EXAMPLES = {
    docx: [
      '2026년 4분기 신제품 출시 제안서를 만들어 줘. 타깃은 20~30대 직장인, 예산 3억 원.',
      '이번 주 주간 팀 회의록을 정리해 줘. 결정사항과 후속조치 담당자·기한 중심으로.',
      '전사 AI 도입 현황 보고서. 도입 배경, 부서별 활용, 개선 과제, 다음 분기 계획.',
      '고객 문의 대응 절차 안내문. 접수부터 종결까지 단계별로.'
    ],
    pptx: [
      '2027년 사업 계획 발표 자료를 피피티로 만들어 줘. 시장 배경, 목표 KPI, 추진 과제, 예산.',
      '신규 서비스 런칭 제안서를 슬라이드로. 문제 정의부터 기대효과·리스크까지.',
      '임원 보고용 3분기 실적 발표자료. 핵심 수치와 전분기 대비 변화 중심.',
      '채용 브랜딩 전략 발표자료. 8장 내외로 간결하게.'
    ],
    xlsx: [
      '부서별 2027년 예산 집행표를 엑셀로. 항목·수량·단가·금액·비중과 합계 수식.',
      '4분기 프로젝트 정산표. 인건비·외주비·운영비 항목별 집계와 월별 추이.',
      '월별 매출·비용·이익 표. 전월 대비 증감률과 연간 합계.',
      '행사 참석자 명단과 비용 정산. 참석 구분·소속·참가비·합계.'
    ]
  };

  var state = {
    type: 'docx',
    purpose: 'report',
    tone: 'formal',
    length: 'normal',
    custom: { purpose: '', tone: '', length: '' },
    attachments: [],
    research: true,
    api: { base: '', key: '', model: '', searchKey: '', remember: false },
    model: null,
    previewInfo: null,
    busy: false,
    abort: null,
    lastInput: null,
    detectLock: false
  };

  /* ------------------------------------------------------------------ utils */
  function toast(text, sub, kind) {
    var wrap = $('toastWrap');
    var t = document.createElement('div');
    t.className = 'toast' + (kind ? ' ' + kind : '');
    t.appendChild(document.createTextNode(text));
    if (sub) {
      var s = document.createElement('small');
      s.textContent = sub;
      t.appendChild(s);
    }
    wrap.appendChild(t);
    setTimeout(function () {
      t.style.opacity = '0';
      t.style.transform = 'translateY(6px)';
      t.style.transition = 'all .25s ease';
      setTimeout(function () { if (t.parentNode) t.parentNode.removeChild(t); }, 260);
    }, kind === 'err' ? 7000 : 4200);
  }

  function show(view) {
    $('viewHome').hidden = view !== 'home';
    $('viewWork').hidden = view !== 'work';
    window.scrollTo({ top: 0, behavior: 'auto' });
  }

  function setBusy(b) {
    state.busy = b;
    $('btnGenerate').disabled = b;
  }

  function safeName(title) {
    return String(title || '문서')
      .replace(/[\\\/:*?"<>|\u0000-\u001f]/g, '')
      .replace(/\s+/g, ' ')
      .replace(/^[.\s]+|[.\s]+$/g, '')
      .slice(0, 60) || '문서';
  }
  function stamp() {
    var d = new Date();
    var m = d.getMonth() + 1, day = d.getDate();
    return '' + d.getFullYear() + (m < 10 ? '0' + m : m) + (day < 10 ? '0' + day : day);
  }
  function timeLabel() {
    var d = new Date();
    return (d.getHours() < 10 ? '0' : '') + d.getHours() + ':' + (d.getMinutes() < 10 ? '0' : '') + d.getMinutes();
  }

  /* ---------------------------------------------------------------- settings */
  function loadSettings() {
    try {
      var s = JSON.parse(localStorage.getItem('oda.settings') || '{}');
      state.api = {
        base: s.base || '',
        model: s.model || '',
        remember: !!s.remember,
        searchKey: s.searchKey || '',
        key: sessionStorage.getItem('oda.key') || (s.remember ? (localStorage.getItem('oda.key') || '') : '')
      };
      if (s.key) { /* legacy plaintext key: move to session storage and drop */ try { localStorage.removeItem('oda.key'); } catch (e) {} }
      if (!state.api.key) {
        /* 예전 형식(oda.settings.key)이 남아 있으면 즉시 지운다 */
        if (s.key) { state.api.key = ''; delete s.key; localStorage.setItem('oda.settings', JSON.stringify(s)); }
      }
    } catch (e) {
      state.api = { base: '', key: '', model: '', searchKey: '', remember: false };
    }
    $('apiBase').value = state.api.base;
    $('apiModel').value = state.api.model;
    $('apiKey').value = state.api.key;
    $('searchKey').value = state.api.searchKey;
    $('rememberKey').checked = state.api.remember;
  }

  function saveSettings() {
    var base = $('apiBase').value.trim();
    var key = $('apiKey').value.trim();
    var model = $('apiModel').value.trim();
    var remember = $('rememberKey').checked;
    var searchKey = $('searchKey').value.trim();

    state.api = { base: base, key: key, model: model, remember: remember, searchKey: searchKey };
    localStorage.setItem('oda.settings', JSON.stringify({ base: base, model: model, remember: remember, searchKey: searchKey }));
    try {
      sessionStorage.setItem('oda.key', key);
      if (remember) localStorage.setItem('oda.key', key);
      else localStorage.removeItem('oda.key');
    } catch (e) { /* 저장 공간이 막힌 경우 */ }
    closeModal('settings');
    toast('설정을 저장했습니다', remember ? '이 기기에 키를 기억합니다' : '탭을 닫으면 키가 사라집니다', 'ok');
    updateKeyHint();
  }

  function updateKeyHint() {
    var ready = !!(state.api.key && state.api.model && state.api.base);
    var btn = $('btnGenerate');
    btn.title = ready ? '' : '설정에서 API 키를 넣으면 실제 내용으로 채워집니다';
  }

  function normalizeBase(base) {
    var b = String(base || '').trim().replace(/\/+$/, '');
    b = b.replace(/\/(chat\/completions|responses|completions)$/i, '');
    return b;
  }

  /* ------------------------------------------------------------------- API */
  function apiUrl(path) { return normalizeBase(state.api.base) + path; }

  async function request(url, body, signal, extraHeaders) {
    var headers = { 'Content-Type': 'application/json' };
    if (state.api.key) headers['Authorization'] = 'Bearer ' + state.api.key;
    if (extraHeaders) Object.keys(extraHeaders).forEach(function (k) { headers[k] = extraHeaders[k]; });
    var res;
    try {
      res = await fetch(url, { method: 'POST', headers: headers, body: JSON.stringify(body), signal: signal });
    } catch (err) {
      if (err && err.name === 'AbortError') throw err;
      var e = new Error('네트워크 오류 — 인터넷 연결이나 Base URL을 확인해 주세요');
      e.code = 'network';
      throw e;
    }
    var text = await res.text();
    var data = null;
    try { data = JSON.parse(text); } catch (e2) {}
    if (!res.ok) {
      var msg = (data && (data.error && (data.error.message || data.error.code))) || (data && data.message) || ('HTTP ' + res.status);
      var err2 = new Error(msg);
      err2.status = res.status;
      err2.code = res.status === 429 ? 'rate' : (res.status >= 500 ? 'server' : 'client');
      err2.retryAfter = res.headers.get('Retry-After');
      throw err2;
    }
    return data || {};
  }

  function sleep(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  async function withRetry(fn, signal, attempts) {
    var max = attempts === undefined ? 2 : attempts;
    var lastErr = null;
    for (var i = 0; i <= max; i++) {
      try { return await fn(); } catch (err) {
        lastErr = err;
        if (err.name === 'AbortError' || signal && signal.aborted) throw err;
        var retryable = err.code === 'network' || err.code === 'rate' || err.code === 'server';
        if (!retryable || i === max) throw err;
        var wait = err.retryAfter ? Math.min(8000, parseInt(err.retryAfter, 10) * 1000) : (i === 0 ? 1500 : 4000);
        await sleep(wait);
      }
    }
    throw lastErr;
  }

  function contentOf(data) {
    if (!data) return '';
    if (typeof data.output_text === 'string' && data.output_text) return data.output_text;
    if (data.choices && data.choices[0]) {
      var c = data.choices[0];
      if (c.message && typeof c.message.content === 'string') return c.message.content;
      if (c.message && Array.isArray(c.message.content)) {
        return c.message.content.map(function (p) { return p.text || ''; }).join('');
      }
      if (typeof c.text === 'string') return c.text;
    }
    if (Array.isArray(data.output)) {
      return data.output.map(function (o) {
        if (o.type === 'message' && Array.isArray(o.content)) return o.content.map(function (c2) { return c2.text || ''; }).join('');
        return '';
      }).join('');
    }
    return '';
  }

  async function callChat(opts) {
    var signal = opts.signal;
    var messages = opts.messages;
    var maxTokens = opts.maxTokens || 4000;

    var baseBody = function (withFormat, withMax) {
      var b = { model: state.api.model, messages: messages, temperature: opts.temperature === undefined ? 0.6 : opts.temperature };
      if (withMax) b.max_tokens = maxTokens;
      if (withFormat) b.response_format = { type: 'json_object' };
      return b;
    };

    var variants = [
      { format: true, max: true },
      { format: false, max: true },
      { format: false, max: false }
    ];
    var lastErr = null;
    for (var v = 0; v < variants.length; v++) {
      try {
        var data = await withRetry(function () {
          return request(apiUrl('/chat/completions'), baseBody(variants[v].format, variants[v].max), signal);
        }, signal);
        return contentOf(data);
      } catch (err) {
        lastErr = err;
        if (err.name === 'AbortError') throw err;
        if (err.status === 400 || err.status === 422) continue;   /* 파라미터 미지원 → 단순화해서 재시도 */
        if (err.status === 404 || err.status === 405) break;      /* 경로가 다름 → responses 시도 */
        throw err;
      }
    }

    /* Responses API 폴백 */
    try {
      var input = messages.map(function (m) {
        return { role: m.role, content: [{ type: m.role === 'system' ? 'input_text' : 'input_text', text: m.content }] };
      });
      var data2 = await withRetry(function () {
        return request(apiUrl('/responses'), { model: state.api.model, input: input, max_output_tokens: maxTokens }, signal);
      }, signal);
      return contentOf(data2);
    } catch (err2) {
      if (err2.name === 'AbortError') throw err2;
      throw lastErr && lastErr.status ? lastErr : err2;
    }
  }

  /* 웹 검색: Responses API의 내장 web_search → Tavily 순서 */
  async function webResearch(input, onStep) {
    var queries = buildQueries(input.prompt);
    var result = { queries: queries, sources: [], digest: '', provider: '', collectedAt: timeLabel(), note: '' };

    /* (a) Responses API + web_search */
    try {
      var prompt = [
        '다음 요청서를 쓰기 전에 필요한 공개 자료를 웹에서 조사해 정리한다.',
        '[요청] ' + input.prompt,
        '[문서 종류] ' + M.TYPE_LABEL[input.type],
        '[지시]',
        '1) 서로 다른 관점의 검색 질의를 3~6개 만들어 조사한다.',
        '2) 확인된 사실과 수치만 적고, 각 문장 끝에 [n] 번호로 출처를 붙인다.',
        '3) 확인되지 않은 값은 쓰지 않는다.',
        '4) 900~1600자로 정리하고, 마지막에 "출처:" 목록을 "번호 | 제목 | URL" 형식으로 적는다.',
        '5) 로그인·유료 자료 안쪽은 볼 수 없으므로 공개 자료만 사용한다.'
      ].join('\n');
      var data = await withRetry(function () {
        return request(apiUrl('/responses'), {
          model: state.api.model,
          tools: [{ type: 'web_search' }],
          tool_choice: 'auto',
          input: [{ role: 'user', content: [{ type: 'input_text', text: prompt }] }]
        }, state.abort ? state.abort.signal : undefined);
      }, state.abort ? state.abort.signal : undefined, 0);

      var text = contentOf(data);
      if (!text) throw new Error('검색 응답이 비어 있습니다');
      var found = collectSources(data, text);
      if (!found.length) throw new Error('검색 출처를 찾지 못했습니다');

      result.provider = 'web_search';
      result.digest = text;
      result.sources = found;
      return result;
    } catch (err) {
      if (err.name === 'AbortError') throw err;
      result.note = '모델이 웹 검색을 지원하지 않아 ' + (state.api.searchKey ? '검색 API로 대체합니다' : '조사 없이 작성합니다');
    }

    /* (b) Tavily */
    if (state.api.searchKey) {
      try {
        var all = [];
        for (var i = 0; i < queries.length; i++) {
          var r = await request('https://api.tavily.com/search', {
            api_key: state.api.searchKey,
            query: queries[i],
            search_depth: 'basic',
            max_results: 5,
            include_answer: false
          }, state.abort ? state.abort.signal : undefined);
          (r.results || []).forEach(function (x) {
            all.push({ title: x.title, url: x.url, snippet: (x.content || '').slice(0, 300) });
          });
        }
        if (all.length) {
          result.provider = 'tavily';
          result.sources = dedupe(all);
          result.digest = result.sources.map(function (s, i2) {
            return '[' + (i2 + 1) + '] ' + s.title + ' — ' + (s.snippet || '') + ' (' + s.url + ')';
          }).join('\n');
          return result;
        }
      } catch (err3) { /* 아래에서 안내 */ }
    }

    /* (c) 조사 없음 */
    result.provider = 'none';
    result.digest = '';
    result.note = '이 모델은 웹 검색을 지원하지 않아 조사 없이 작성합니다. (설정에서 Tavily 키를 넣으면 검색할 수 있습니다)';
    return result;
  }

  function buildQueries(prompt) {
    var base = String(prompt || '').replace(/\s+/g, ' ').trim();
    var core = base.replace(/(만들어\s*줘|작성해\s*줘|써\s*줘|해\s*줘|주세요|피피티로|엑셀로|워드로)/g, '').trim();
    var q = [core];
    q.push(core + ' 시장 규모 통계');
    q.push(core + ' 사례 동향');
    q.push(core + ' 정부 정책 자료');
    return q.filter(function (x) { return x.length > 2; }).slice(0, 4);
  }

  function collectSources(data, text) {
    var out = [];
    function push(url, title) {
      if (!url || !/^https?:\/\//i.test(url)) return;
      out.push({ title: title || url, url: url });
    }
    (function walk(node) {
      if (!node) return;
      if (Array.isArray(node)) { node.forEach(walk); return; }
      if (typeof node !== 'object') return;
      if (node.type === 'url_citation' && node.url) push(node.url, node.title);
      if (node.type === 'web_search_call' && node.action) {
        if (Array.isArray(node.action.sources)) node.action.sources.forEach(function (s) { push(s.url || s.uri, s.title); });
        if (node.action.url) push(node.action.url, node.action.title);
      }
      if (Array.isArray(node.sources)) node.sources.forEach(function (s) { if (s && typeof s === 'object') push(s.url, s.title); });
      Object.keys(node).forEach(function (k) {
        if (k === 'url' || k === 'uri') return;
        walk(node[k]);
      });
    })(data);
    /* 본문의 "출처:" 목록도 읽는다 */
    var re = /(https?:\/\/[^\s)\]]+)/g;
    var m;
    while ((m = re.exec(text || ''))) push(m[1], '');
    return dedupe(out);
  }

  function dedupe(list) {
    var seen = {};
    var out = [];
    list.forEach(function (s) {
      var u = String(s.url || '').replace(/[.,;)]+$/, '');
      if (!u || seen[u]) return;
      seen[u] = 1;
      out.push({ title: String(s.title || u).replace(/\s+/g, ' ').slice(0, 160), url: u, snippet: s.snippet || '' });
    });
    return out.slice(0, 12);
  }

  /* -------------------------------------------------------------- pipeline */
  function collectInput() {
    return {
      prompt: $('prompt').value.trim(),
      type: state.type,
      purpose: state.purpose,
      purposeLabel: state.purpose === 'custom' && state.custom.purpose.trim() ? state.custom.purpose.trim() : PURPOSE_LABEL[state.purpose],
      purposeCustom: state.purpose === 'custom' ? state.custom.purpose.trim() : '',
      tone: state.tone,
      toneLabel: state.tone === 'custom' && state.custom.tone.trim() ? state.custom.tone.trim() : TONE_LABEL[state.tone],
      toneCustom: state.tone === 'custom' ? state.custom.tone.trim() : '',
      length: state.length,
      lengthCustom: state.length === 'custom' ? state.custom.length.trim() : '',
      org: $('org').value.trim(),
      dept: $('dept').value.trim(),
      author: $('author').value.trim(),
      date: O.todayLabel(),
      research: state.research,
      attachments: state.attachments.filter(function (a) { return a.status === 'done' && (a.text || (a.images || []).length); })
    };
  }

  function attachmentDigest(input) {
    var list = input.attachments;
    if (!list.length) return '';
    return list.map(function (a) {
      if (a.text) {
        return '[첨부: ' + a.name + '] (' + a.chars + '자)\n' + a.text.slice(0, 6000) +
          (a.text.length > 6000 ? '\n…(이하 생략)' : '');
      }
      return '[첨부 이미지: ' + a.name + '] (이미지 파일 — 문서에 참고자료로 삽입)';
    }).join('\n\n').slice(0, 20000);
  }

  function stepSet(name, mode) {
    var li = document.querySelector('.steps li[data-step="' + name + '"]');
    if (!li) return;
    li.classList.remove('is-active', 'is-done', 'is-error');
    if (mode) li.classList.add('is-' + mode);
  }
  function progress(pct, note) {
    $('progressBar').style.width = Math.max(0, Math.min(100, pct)) + '%';
    if (note !== undefined) {
      $('progressNote').hidden = !note;
      $('progressNote').textContent = note || '';
    }
  }

  async function generate(input) {
    if (!input.prompt) { toast('무엇을 만들지 먼저 적어 주세요', null, 'err'); return; }
    if (input.purposeCustom) rememberPurpose(input.purposeCustom);
    if (input.purpose === 'custom' && !input.purposeCustom) { toast('문서 목적을 적어 주세요', '비워 두면 기본값(보고서)으로 만듭니다', 'err'); }
    var hasKey = !!(state.api.key && state.api.model && state.api.base);
    state.abort = new AbortController();
    var signal = state.abort.signal;

    show('work');
    $('progressPanel').hidden = false;
    $('resultPanel').hidden = true;
    $('dock').hidden = true;
    $('btnRegenerate').hidden = true;
    $('btnEditSection').hidden = true;
    $('btnDownload').hidden = true;
    $('workTitle').textContent = '문서를 만들고 있습니다';
    $('workSub').textContent = M.TYPE_LABEL[input.type] + ' · ' + input.purposeLabel;
    $('progressKind').textContent = M.TYPE_LABEL[input.type] + ' 문서';
    $('progressTitle').textContent = '문서를 만들고 있습니다';
    $('progressSub').textContent = hasKey
      ? '요청하신 내용을 조사하고 검증해 파일로 만듭니다. 보통 20~60초 걸립니다.'
      : 'API 키가 없어 예시 템플릿으로 초안을 만듭니다.';
    progress(4, '');
    Array.prototype.forEach.call(document.querySelectorAll('.steps li'), function (li) { li.classList.remove('is-active', 'is-done', 'is-error'); });

    var started = Date.now();
    var timer = setInterval(function () {
      var s = Math.floor((Date.now() - started) / 1000);
      $('elapsed').textContent = s + '초';
    }, 500);
    $('elapsed').textContent = '0초';
    setBusy(true);

    try {
      var research = null;
      var sources = [];
      var warning = '';

      if (!hasKey) {
        /* 키 없이도 막히지 않게: 템플릿 초안 */
        stepSet('research', 'done');
        stepSet('draft', 'active');
        progress(30);
        await sleep(400);
        var tm = M.templateDraft(input);
        tm.images = input.attachments.filter(function (a) { return (a.images || []).length; })
          .reduce(function (acc, a) { return acc.concat(a.images); }, []);
        state.model = tm;
        stepSet('draft', 'done');
        stepSet('verify', 'done');
        stepSet('build', 'active');
        progress(80);
        await renderResult(state.model, { animate: true });
        progress(100);
        $('workTitle').textContent = '템플릿 초안이 준비되었습니다';
        $('workSub').textContent = '설정에서 AI 키를 넣으면 실제 내용으로 채워집니다';
        toast('템플릿 초안을 만들었습니다', 'AI 키를 넣으면 내용이 채워집니다', 'ok');
        return;
      }

      /* 1) 조사 */
      if (input.research) {
        stepSet('research', 'active');
        progress(10, '');
        research = await webResearch(input, stepSet);
        sources = research.sources || [];
        if (research.provider === 'none') {
          warning = research.note;
          progress(18, warning);
        } else {
          progress(22, '검색어 ' + research.queries.length + '건 · 출처 ' + sources.length + '건');
        }
        stepSet('research', 'done');
      } else {
        stepSet('research', 'done');
      }

      /* 2) 작성 */
      stepSet('draft', 'active');
      progress(30);
      var attDigest = attachmentDigest(input);
      var draftInput = Object.assign({}, input, { attachmentDigest: attDigest });
      var userPrompt = M.draftPrompt(draftInput, research);
      var messages = [
        { role: 'system', content: M.systemPrompt() },
        { role: 'user', content: userPrompt }
      ];
      var raw = await callChat({ messages: messages, maxTokens: input.length === 'long' ? 6000 : 4200, signal: signal });
      var parsed = M.parseJson(raw);
      if (!parsed) {
        var raw2 = await callChat({
          messages: messages.concat([
            { role: 'assistant', content: raw.slice(0, 3000) },
            { role: 'user', content: '방금 출력이 JSON으로 파싱되지 않았습니다. 설명 없이 유효한 JSON 객체 하나만 다시 출력하세요.' }
          ]),
          maxTokens: 4200,
          temperature: 0.2,
          signal: signal
        });
        parsed = M.parseJson(raw2);
      }
      if (!parsed) throw new Error('모델 응답을 문서 구조로 해석하지 못했습니다. 다시 생성해 주세요.');

      /* 출처 병합: 웹 + 첨부 */
      var allSources = sources.slice();
      input.attachments.forEach(function (a) {
        if (a.text) allSources.push({ title: '첨부: ' + a.name, url: '첨부 파일', snippet: a.text.slice(0, 120), kind: 'attachment' });
      });
      var model = M.normalize(parsed, {
        type: input.type,
        org: input.org,
        dept: input.dept,
        author: input.author,
        purposeLabel: input.purposeLabel,
        sources: allSources,
        research: research ? {
          queries: research.queries,
          collectedAt: research.collectedAt,
          provider: research.provider
        } : { queries: [], collectedAt: timeLabel(), provider: 'none' }
      });
      model.images = input.attachments.filter(function (a) { return (a.images || []).length; })
        .reduce(function (acc, a) { return acc.concat(a.images); }, []);

      progress(58);
      stepSet('draft', 'done');

      /* 3) 검증 (1패스) */
      if (model.claims.length && sources.length) {
        stepSet('verify', 'active');
        progress(66);
        try {
          var vraw = await callChat({
            messages: [{ role: 'system', content: '너는 사실 검증 담당자다. JSON만 출력한다.' },
              { role: 'user', content: M.verifyPrompt(model.claims.map(function (c) {
                return { id: c.id, text: c.text, sources: c.sources };
              }), research) }],
            maxTokens: 1800,
            temperature: 0.1,
            signal: signal
          });
          var vparsed = M.parseJson(vraw);
          if (vparsed && Array.isArray(vparsed.claims)) {
            var labelMap = { verified: 'verified', single: 'single', 'single-source': 'single', conflict: 'conflict', unverified: 'unverified' };
            vparsed.claims.forEach(function (vc) {
              var target = model.claims.filter(function (c) { return c.id === Number(vc.i || vc.id); })[0];
              if (!target) return;
              var st = labelMap[String(vc.status || '').toLowerCase()];
              if (st) target.status = st;
              if (Array.isArray(vc.sourceIds) && vc.sourceIds.length) {
                target.sources = vc.sourceIds.map(Number).filter(function (n) { return n >= 1 && n <= model.sources.length; });
              }
              if (vc.note) target.note = M.clean(vc.note).slice(0, 200);
              if (vc.conflict) target.note = (target.note ? target.note + ' · ' : '') + '출처 간 차이: ' + M.clean(vc.conflict).slice(0, 160);
            });
            var sum = { verified: 0, single: 0, conflict: 0, unverified: 0, total: model.claims.length };
            model.claims.forEach(function (c) { if (sum[c.status] !== undefined) sum[c.status]++; });
            model.verification.summary = sum;
          }
        } catch (e) {
          if (e.name === 'AbortError') throw e;
          warning = (warning ? warning + ' / ' : '') + '검증 호출에 실패해 일부 항목이 미확인으로 남았습니다';
        }
        stepSet('verify', 'done');
      } else {
        stepSet('verify', 'done');
      }

      /* 4) 파일 생성 */
      stepSet('build', 'active');
      progress(86);
      state.model = model;
      await renderResult(model, { animate: true });

      progress(100);
      $('workTitle').textContent = model.meta.title;
      $('workSub').textContent = M.TYPE_LABEL[model.type] + ' · ' + model.meta.purposeLabel + ' · ' + model.meta.date;
      if (warning) $('progressNote').hidden = false;
      return;
    } catch (err) {
      if (err.name === 'AbortError') {
        toast('생성을 취소했습니다', null);
        show('home');
        return;
      }
      var msg = err.message || '알 수 없는 오류';
      $('progressPanel').hidden = false;
      $('resultPanel').hidden = true;
      $('progressTitle').textContent = '문서를 만들지 못했습니다';
      $('progressSub').textContent = msg;
      $('progressKind').textContent = '오류';
      document.querySelectorAll('.steps li').forEach(function (li) {
        if (li.classList.contains('is-active')) { li.classList.remove('is-active'); li.classList.add('is-error'); }
      });
      progress(0, err.status === 401 || err.status === 403 ? 'API 키나 모델 권한을 확인해 주세요. 설정에서 연결 테스트를 해 볼 수 있습니다.' : '');
      toast('생성 실패', msg, 'err');
    } finally {
      clearInterval(timer);
      setBusy(false);
      state.abort = null;
    }
  }

  async function renderResult(model, opts) {
    opts = opts || {};
    var panel = $('resultPanel');
    $('progressPanel').hidden = true;
    panel.hidden = false;
    $('dock').hidden = false;

    var meta = model.meta;
    var info = window.Preview.render($('preview'), model, {
      animate: !!opts.animate,
      onDone: function () { }
    });
    state.previewInfo = info;

    /* 결과 상단 정보 */
    var box = $('resultMeta');
    box.innerHTML = '';
    var typeBadge = document.createElement('span');
    typeBadge.className = 'badge info';
    typeBadge.textContent = M.TYPE_LABEL[model.type] + (model.type === 'pptx' ? ' · ' + info.slides + '장' : model.type === 'xlsx' ? ' · ' + info.sheets + '시트' : ' · ' + info.pages + '페이지');
    box.appendChild(typeBadge);

    if (model.sources.length) {
      var srcBadge = document.createElement('span');
      srcBadge.className = 'badge';
      srcBadge.textContent = '출처 ' + model.sources.length + '건';
      box.appendChild(srcBadge);
    }

    if (model.claims.length) {
      var v = model.verification.summary;
      var wrap = document.createElement('div');
      wrap.className = 'vsum';
      var defs = [
        ['verified', '확인', 'ok'],
        ['single', '단일 출처', 'single'],
        ['conflict', '불일치', 'conflict'],
        ['unverified', '미확인', 'unverified']
      ];
      defs.forEach(function (d) {
        var b = document.createElement('span');
        b.className = 'badge ' + d[2];
        var dot = document.createElement('span');
        dot.className = 'bdot';
        b.appendChild(dot);
        b.appendChild(document.createTextNode(d[1] + ' ' + (v[d[0]] || 0)));
        wrap.appendChild(b);
      });
      box.appendChild(wrap);
    }

    var line = document.createElement('div');
    line.className = 'meta-line';
    var research = model.research || {};
    var bits = [];
    if (research.queries && research.queries.length) bits.push('검색 ' + research.queries.length + '건');
    if (model.sources.length) bits.push('참고 출처 ' + model.sources.length + '건');
    if (research.collectedAt) bits.push('조회 ' + research.collectedAt);
    bits.push(model.claims.length ? '검증 1패스' : '검증 미실시');
    line.textContent = bits.join('  ·  ');
    box.appendChild(line);

    if (model.research && model.research.provider === 'none') {
      var warn = document.createElement('div');
      warn.className = 'badge single';
      warn.textContent = '웹 검색 미지원 — 조사 없이 작성';
      box.appendChild(warn);
    }

    $('btnRegenerate').hidden = false;
    $('btnEditSection').hidden = false;
    $('btnDownload').hidden = false;

    /* 섹션 선택 목록 */
    var sel = $('editSection');
    sel.innerHTML = '';
    var items = model.type === 'xlsx'
      ? (model.sheets || []).map(function (s, i) { return { v: 'sheet:' + i, t: '시트 · ' + (s.title || s.name) }; })
      : (model.sections || []).map(function (s, i) { return { v: 'sec:' + i, t: '섹션 ' + (i + 1) + ' · ' + s.heading }; });
    if (!items.length) items = [{ v: 'all', t: '문서 전체' }];
    items.forEach(function (it) {
      var o = document.createElement('option');
      o.value = it.v;
      o.textContent = it.t;
      sel.appendChild(o);
    });
    if (model.type !== 'xlsx' && model.sections.length) sel.value = 'sec:0';
    else if (model.sheets && model.sheets.length) sel.value = 'sheet:0';

    saveRecent(model);
  }

  /* ------------------------------------------------------------- 다운로드 */
  function buildBytes(model, type) {
    if (type === 'docx') return window.OOXMLDocx.build(model);
    if (type === 'pptx') return window.OOXMLPptx.build(model);
    return window.OOXMLXlsx.build(model);
  }

  function download(type) {
    var model = state.model;
    if (!model) { toast('먼저 문서를 만들어 주세요', null, 'err'); return; }
    var fmt = type || model.type;
    var bytes;
    try {
      bytes = buildBytes(model, fmt);
    } catch (err) {
      toast('파일 생성 실패', err.message || '', 'err');
      return;
    }
    if (!bytes || !bytes.length) { toast('파일 생성 실패', '빈 파일이 만들어졌습니다', 'err'); return; }

    /* 다운로드 전 자체 검증 */
    var check = null;
    try { check = window.SelfCheck ? window.SelfCheck.run(model, fmt, bytes) : null; } catch (e) { check = null; }
    state.lastCheck = check;
    if (check && !check.ok) {
      showCheckWarning(check, function () { saveFile(bytes, fmt, model); }, function () {
        closeModal('check');
        show('home');
        setTimeout(function () { $('composer').requestSubmit(); }, 60);
      });
      return;
    }
    saveFile(bytes, fmt, model);
    if (check) {
      var detail = fmt === 'xlsx'
        ? '수식 ' + check.formulas + '개 재계산 일치'
        : (fmt === 'pptx' ? '슬라이드 ' + check.slides + '장·표 ' + check.tables + '개 점검' : '표 ' + check.tables + '개 점검');
      var soft = check.issues.filter(function (i) { return i.soft; }).length;
      toast('자체 검증 통과', detail + (soft ? ' · 참고 ' + soft + '건' : ''), 'ok');
    }
  }

  function showCheckWarning(check, onGo, onRetry) {
    $('checkSummary').textContent = (check.type === 'xlsx'
      ? '수식 ' + check.formulas + '개 중 ' + check.mismatched.length + '건이 캐시 값과 다릅니다. '
      : '표 ' + (check.tables || 0) + '개·슬라이드 ' + (check.slides || 0) + '장을 점검했습니다. ') +
      '확인이 필요한 항목 ' + check.hard.length + '건' +
      (check.labels && (check.labels.unverified || check.labels.conflict)
        ? ' · 문서 내 미확인 ' + (check.labels.unverified || 0) + '건, 불일치 ' + (check.labels.conflict || 0) + '건'
        : '');
    var ul = $('checkList');
    ul.innerHTML = '';
    check.issues.slice(0, 24).forEach(function (i) {
      var li = document.createElement('li');
      if (i.soft) li.className = 'soft';
      var b = document.createElement('b');
      b.textContent = i.area || '문서';
      li.appendChild(b);
      li.appendChild(document.createTextNode(i.msg));
      ul.appendChild(li);
    });
    $('btnForceDownload').onclick = function () { closeModal('check'); onGo(); };
    $('btnRegenFromCheck').onclick = onRetry;
    openModal('check');
  }

  function saveFile(bytes, fmt, model) {
    var name = safeName(model.meta.title) + '_' + stamp() + '.' + fmt;
    var blob = new Blob([bytes], { type: MIME[fmt] });
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = name;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    setTimeout(function () {
      if (a.parentNode) a.parentNode.removeChild(a);
      URL.revokeObjectURL(url);
    }, 4000);
    toast('다운로드를 시작했습니다', name + ' · ' + Math.max(1, Math.round(bytes.length / 1024)) + 'KB', 'ok');
  }

  /* --------------------------------------------------------------- 최근 문서 */
  function saveRecent(model) {
    try {
      var list = JSON.parse(localStorage.getItem('oda.recent') || '[]');
      list.unshift({
        at: Date.now(),
        type: model.type,
        title: model.meta.title,
        model: model
      });
      /* 같은 제목 중복 제거 */
      var seen = {};
      list = list.filter(function (x) {
        var k = x.type + '|' + x.title;
        if (seen[k]) return false;
        seen[k] = 1;
        return true;
      }).slice(0, 6);
      localStorage.setItem('oda.recent', JSON.stringify(list));
      renderRecent();
    } catch (e) { /* 용량 초과 등은 무시 */ }
  }

  function renderRecent() {
    var list = [];
    try { list = JSON.parse(localStorage.getItem('oda.recent') || '[]'); } catch (e) {}
    var sec = $('recentSection');
    var grid = $('recentGrid');
    grid.innerHTML = '';
    if (!list.length) { sec.hidden = true; $('btnRecent').hidden = true; return; }
    sec.hidden = false;
    $('btnRecent').hidden = false;
    list.forEach(function (item, i) {
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'recent-item';
      var ico = document.createElement('span');
      ico.className = 'type-ico ' + (item.type === 'docx' ? 'ico-word' : item.type === 'pptx' ? 'ico-ppt' : 'ico-xls');
      ico.textContent = item.type === 'docx' ? 'W' : item.type === 'pptx' ? 'P' : 'X';
      var body = document.createElement('span');
      body.className = 'r-body';
      var t = document.createElement('span');
      t.className = 'r-title';
      t.textContent = item.title;
      var m = document.createElement('span');
      m.className = 'r-meta';
      m.textContent = M.TYPE_LABEL[item.type] + ' · ' + new Date(item.at).toLocaleDateString('ko-KR');
      body.appendChild(t);
      body.appendChild(m);
      b.appendChild(ico);
      b.appendChild(body);
      b.addEventListener('click', function () { openRecent(item); });
      grid.appendChild(b);
    });
  }

  function openRecent(item) {
    state.model = item.model;
    show('work');
    $('progressPanel').hidden = true;
    $('resultPanel').hidden = false;
    $('dock').hidden = false;
    $('workTitle').textContent = item.title;
    $('workSub').textContent = M.TYPE_LABEL[item.type] + ' · 최근 문서';
    $('btnRegenerate').hidden = false;
    $('btnEditSection').hidden = false;
    $('btnDownload').hidden = false;
    renderResult(item.model, { animate: false });
  }

  /* ------------------------------------------------------------- 부분 수정 */
  async function editSection() {
    var model = state.model;
    if (!model) return;
    var instruction = $('editInstruction').value.trim();
    if (!instruction) { toast('어떻게 고칠지 적어 주세요', null, 'err'); return; }
    if (!(state.api.key && state.api.base && state.api.model)) {
      toast('부분 수정에는 API 키가 필요합니다', '설정에서 AI를 연결해 주세요', 'err');
      return;
    }
    var target = $('editSection').value;
    var isSheet = target.indexOf('sheet:') === 0;
    var idx = Number(target.split(':')[1]);
    $('btnDoEdit').disabled = true;
    $('editResult').textContent = '다시 쓰는 중…';
    $('editResult').className = 'test-result';

    try {
      var current = isSheet ? model.sheets[idx] : (target === 'all' ? model : model.sections[idx]);
      var instructionPrompt = [
        '아래는 완성된 문서의 일부다. 사용자의 지시대로 이 부분만 다시 쓴다.',
        '[지시] ' + instruction,
        '[현재 내용 JSON] ' + JSON.stringify(current).slice(0, 8000),
        '[문서 맥락] 제목: ' + model.meta.title + ' / 목적: ' + model.meta.purposeLabel,
        isSheet
          ? '[출력] {"sheet":{...}} 형태의 JSON만. columns/rows 구조와 type을 유지하고, 수치와 합계를 일관되게.'
          : '[출력] {"section":{...}} 형태의 JSON만. heading/lead/paragraphs/bullets/table 구조 유지. 문체는 기존과 같게.',
        '설명·코드블록 없이 JSON만 출력한다.'
      ].join('\n');

      var raw = await callChat({
        messages: [{ role: 'system', content: M.systemPrompt() }, { role: 'user', content: instructionPrompt }],
        maxTokens: 3000,
        temperature: 0.5
      });
      var parsed = M.parseJson(raw);
      if (!parsed) throw new Error('응답을 해석하지 못했습니다. 다시 시도해 주세요.');
      var next = Object.assign({}, model);

      if (isSheet && parsed.sheet) {
        var cols = parsed.sheet.columns || current.columns;
        var rows = parsed.sheet.rows || current.rows;
        next.sheets = model.sheets.slice();
        next.sheets[idx] = Object.assign({}, current, {
          title: parsed.sheet.title || current.title,
          note: parsed.sheet.note || current.note,
          columns: cols,
          rows: rows
        });
      } else if (parsed.section) {
        next.sections = model.sections.slice();
        next.sections[idx] = Object.assign({}, current, parsed.section);
      } else if (parsed.heading || parsed.bullets || parsed.columns) {
        next.sections = model.sections.slice();
        next.sections[idx] = Object.assign({}, current, parsed);
      } else {
        throw new Error('바꿀 내용을 찾지 못했습니다.');
      }

      /* 재계산·정규화 */
      var normalized = M.normalize(next, { type: model.type, sources: model.sources, research: model.research });
      normalized.claims = model.claims;
      normalized.verification = model.verification;
      normalized.sources = model.sources;
      normalized.images = model.images;
      state.model = normalized;
      closeModal('edit');
      $('editInstruction').value = '';
      await renderResult(normalized, { animate: true });
      toast('선택한 부분을 다시 썼습니다', null, 'ok');
    } catch (err) {
      $('editResult').textContent = err.message || '실패';
      $('editResult').className = 'test-result err';
    } finally {
      $('btnDoEdit').disabled = false;
    }
  }

  /* ---------------------------------------------------------------- 첨부 UI */
  function renderAttachments() {
    var ul = $('attachList');
    ul.innerHTML = '';
    state.attachments.forEach(function (a, i) {
      var li = document.createElement('li');
      if (a.status === 'error') li.className = 'is-error';
      var badge = document.createElement('span');
      badge.className = 'a-badge';
      badge.textContent = (a.kind || 'file').toUpperCase().slice(0, 4);
      var name = document.createElement('span');
      name.className = 'a-name';
      name.textContent = a.name;
      var meta = document.createElement('span');
      meta.className = 'a-meta';
      if (a.status === 'reading') meta.textContent = '읽는 중…';
      else if (a.status === 'error') meta.textContent = a.error || '읽지 못했습니다';
      else if ((a.images || []).length) meta.textContent = '이미지 · 문서에 삽입';
      else meta.textContent = a.chars + '자 · ' + Math.max(1, Math.round(a.size / 1024)) + 'KB';
      var x = document.createElement('button');
      x.type = 'button';
      x.className = 'a-x';
      x.setAttribute('aria-label', a.name + ' 제거');
      x.textContent = '×';
      x.addEventListener('click', function () {
        state.attachments.splice(i, 1);
        renderAttachments();
      });
      li.appendChild(badge);
      li.appendChild(name);
      li.appendChild(meta);
      li.appendChild(x);
      ul.appendChild(li);
    });
  }

  async function addFiles(files) {
    var arr = Array.prototype.slice.call(files || []);
    if (!arr.length) return;
    var room = 10 - state.attachments.length;
    if (room <= 0) { toast('첨부는 최대 10개까지입니다', null, 'err'); return; }
    if (arr.length > room) {
      toast('첨부는 최대 10개까지입니다', (arr.length - room) + '개는 추가하지 않았습니다', 'err');
      arr = arr.slice(0, room);
    }
    var created = arr.map(function (f) {
      var item = { name: f.name, size: f.size, kind: (f.name.split('.').pop() || '').toLowerCase(), status: 'reading', text: '', chars: 0, images: [] };
      state.attachments.push(item);
      return { file: f, item: item };
    });
    renderAttachments();
    for (var i = 0; i < created.length; i++) {
      var res = await window.Attachments.read(created[i].file);
      var item = created[i].item;
      item.text = res.text || '';
      item.chars = res.chars || 0;
      item.images = res.images || [];
      item.status = res.error ? 'error' : 'done';
      item.error = res.error || '';
      renderAttachments();
    }
    var ok = state.attachments.filter(function (a) { return a.status === 'done'; }).length;
    toast(ok + '개 첨부를 읽었습니다', '내용은 이 브라우저에서만 처리됩니다', 'ok');
  }


  function toggleCustom(kind, on) {
    var input = $(kind + 'Custom');
    if (!input) return;
    input.hidden = !on;
    if (on) {
      input.focus();
      renderPurposeHistory();
    }
  }

  function purposeHistory() {
    try { return JSON.parse(localStorage.getItem('oda.purposeHistory') || '[]'); } catch (e) { return []; }
  }
  function rememberPurpose(text) {
    var t = String(text || '').trim();
    if (!t) return;
    var list = purposeHistory().filter(function (x) { return x !== t; });
    list.unshift(t);
    try { localStorage.setItem('oda.purposeHistory', JSON.stringify(list.slice(0, 5))); } catch (e) {}
  }
  function renderPurposeHistory() {
    var box = $('purposeHistory');
    if (!box) return;
    var list = purposeHistory();
    box.innerHTML = '';
    if (!list.length) { box.hidden = true; return; }
    box.hidden = false;
    list.forEach(function (t) {
      var b = document.createElement('button');
      b.type = 'button';
      b.textContent = t;
      b.addEventListener('click', function () {
        $('purposeCustom').value = t;
        state.custom.purpose = t;
      });
      box.appendChild(b);
    });
  }

  /* ------------------------------------------------------------------ 모달 */
  function openModal(name) {
    var m = $(name + 'Modal');
    if (!m) return;
    m.hidden = false;
    document.body.style.overflow = 'hidden';
    var focusable = m.querySelector('input, select, textarea, button');
    if (focusable && name === 'settings') $('apiBase').focus();
  }
  function closeModal(name) {
    var m = $(name + 'Modal');
    if (!m) return;
    m.hidden = true;
    document.body.style.overflow = '';
  }

  /* ------------------------------------------------------------------- 초기화 */
  function setType(type, opts) {
    state.type = type;
    Array.prototype.forEach.call(document.querySelectorAll('.type-chip'), function (b) {
      var on = b.dataset.type === type;
      b.classList.toggle('is-active', on);
      b.setAttribute('aria-checked', on ? 'true' : 'false');
    });
    /* 예시 프롬프트 교체 */
    var ex = $('examples');
    ex.innerHTML = '';
    (EXAMPLES[type] || []).forEach(function (text) {
      var b = document.createElement('button');
      b.type = 'button';
      b.textContent = text;
      b.addEventListener('click', function () {
        $('prompt').value = text;
        updateCount();
        detectType();
      });
      ex.appendChild(b);
    });
    /* 기본 목적 */
    if (!opts || opts.resetPurpose) {
      var map = { docx: 'report', pptx: 'proposal', xlsx: 'budget' };
      if (state.type !== (opts && opts.prevType)) setPurpose(map[type] || 'report');
    }
    updateKeyHint();
  }

  function setPurpose(p) {
    state.purpose = p;
    Array.prototype.forEach.call($('optPurpose').children, function (b) {
      b.classList.toggle('is-on', b.dataset.value === p);
    });
  }

  function updateCount() {
    var v = $('prompt').value;
    $('promptCount').textContent = v.length + ' / 2000';
  }

  function detectType() {
    var text = $('prompt').value;
    var detected = M.detectType(text);
    var line = $('detectLine');
    if (!detected) { line.hidden = true; return; }
    if (detected !== state.type) {
      setType(detected);
      line.hidden = false;
      line.textContent = '프롬프트에 맞춰 ' + M.TYPE_LABEL[detected] + '로 만들게요 · 직접 바꿀 수 있어요';
    } else {
      line.hidden = false;
      line.textContent = M.TYPE_LABEL[detected] + '로 만들게요 · 직접 바꿀 수 있어요';
    }
  }

  async function testConnection() {
    var base = $('apiBase').value.trim();
    var key = $('apiKey').value.trim();
    var model = $('apiModel').value.trim();
    var out = $('testResult');
    if (!base || !key || !model) {
      out.textContent = 'Base URL·키·모델을 모두 넣어 주세요';
      out.className = 'test-result err';
      return;
    }
    var prev = state.api;
    state.api = { base: base, key: key, model: model, searchKey: prev.searchKey, remember: prev.remember };
    out.textContent = '확인 중…';
    out.className = 'test-result';
    try {
      var data = await request(apiUrl('/models'), null, undefined);
      var names = (data.data || data.models || []).map(function (m) { return m.id || m.name; });
      if (names.length && names.indexOf(model) < 0) {
        out.textContent = '연결되었습니다. 다만 모델 목록에 "' + model + '"이(가) 없습니다.';
        out.className = 'test-result';
      } else {
        out.textContent = '연결되었습니다' + (names.length ? ' (모델 ' + names.length + '개 확인)' : '');
        out.className = 'test-result ok';
      }
    } catch (err) {
      /* /models를 막는 제공자도 있다 → 짧은 대화로 확인 */
      try {
        var txt = await callChat({
          messages: [{ role: 'user', content: '연결 확인. "OK"라고만 답해.' }],
          maxTokens: 20,
          temperature: 0
        });
        out.textContent = txt ? '연결되었습니다 (모델 응답 확인)' : '연결되었지만 응답이 비어 있습니다';
        out.className = 'test-result ok';
      } catch (err2) {
        out.textContent = err2.message || '연결하지 못했습니다';
        out.className = 'test-result err';
      }
    } finally {
      state.api = prev;
    }
  }

  /* 이벤트 연결 */
  function bind() {
    document.querySelectorAll('.type-chip').forEach(function (b) {
      b.addEventListener('click', function () {
        state.detectLock = true;
        setType(b.dataset.type, { resetPurpose: true });
        $('detectLine').hidden = true;
        setTimeout(function () { state.detectLock = false; }, 0);
      });
    });

    document.querySelectorAll('.chips').forEach(function (group) {
      group.addEventListener('click', function (e) {
        var btn = e.target.closest('.chip');
        if (!btn) return;
        Array.prototype.forEach.call(group.children, function (b) { b.classList.remove('is-on'); });
        btn.classList.add('is-on');
        var id = group.id;
        if (id === 'optPurpose') { state.purpose = btn.dataset.value; toggleCustom('purpose', btn.dataset.value === 'custom'); }
        if (id === 'optTone') { state.tone = btn.dataset.value; toggleCustom('tone', btn.dataset.value === 'custom'); }
        if (id === 'optLength') { state.length = btn.dataset.value; toggleCustom('length', btn.dataset.value === 'custom'); }
      });
    });

    $('prompt').addEventListener('input', function () {
      updateCount();
      detectType();
    });
    $('researchToggle').addEventListener('change', function (e) { state.research = e.target.checked; });
    ['purpose', 'tone', 'length'].forEach(function (k) {
      var input = $(k + 'Custom');
      if (!input) return;
      input.addEventListener('input', function () { state.custom[k] = input.value.slice(0, 200); });
      input.addEventListener('blur', function () { if (k === 'purpose') rememberPurpose(input.value); });
    });
    renderPurposeHistory();

    $('attachBtn').addEventListener('click', function () { $('fileInput').click(); });
    $('fileInput').addEventListener('change', function (e) {
      addFiles(e.target.files);
      e.target.value = '';
    });
    ['dragover', 'dragenter'].forEach(function (ev) {
      $('composer').addEventListener(ev, function (e) {
        e.preventDefault();
        $('attachBtn').classList.add('is-over');
      });
    });
    ['dragleave', 'drop'].forEach(function (ev) {
      $('composer').addEventListener(ev, function (e) {
        e.preventDefault();
        $('attachBtn').classList.remove('is-over');
        if (ev === 'drop' && e.dataTransfer && e.dataTransfer.files) addFiles(e.dataTransfer.files);
      });
    });

    $('composer').addEventListener('submit', function (e) {
      e.preventDefault();
      if (state.busy) return;
      generate(collectInput());
    });

    $('btnSettings').addEventListener('click', function () { openModal('settings'); });
    $('btnSaveSettings').addEventListener('click', saveSettings);
    $('btnTest').addEventListener('click', testConnection);
    $('btnEye').addEventListener('click', function () {
      var inp = $('apiKey');
      inp.type = inp.type === 'password' ? 'text' : 'password';
    });
    document.querySelectorAll('[data-close]').forEach(function (b) {
      b.addEventListener('click', function () { closeModal(b.dataset.close); });
    });
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') { closeModal('settings'); closeModal('edit'); }
    });

    $('btnBack').addEventListener('click', function () { show('home'); });
    $('btnRegenerate').addEventListener('click', function () {
      show('home');
      setTimeout(function () { $('composer').requestSubmit(); }, 60);
    });
    $('btnRegenerate2').addEventListener('click', function () {
      show('home');
      setTimeout(function () { $('composer').requestSubmit(); }, 60);
    });
    $('btnDownload').addEventListener('click', function () { download(); });
    $('btnDownload2').addEventListener('click', function () { download(); });
    $('btnDownloadDock').addEventListener('click', function () { download(); });

    $('btnFmtToggle').addEventListener('click', function (e) {
      e.stopPropagation();
      var pop = $('fmtPop');
      pop.hidden = !pop.hidden;
      $('btnFmtToggle').setAttribute('aria-expanded', pop.hidden ? 'false' : 'true');
    });
    $('fmtPop').addEventListener('click', function (e) {
      var b = e.target.closest('button[data-fmt]');
      if (!b) return;
      $('fmtPop').hidden = true;
      download(b.dataset.fmt);
    });
    document.addEventListener('click', function (e) {
      if (!e.target.closest('.fmt-menu')) $('fmtPop').hidden = true;
    });

    $('btnEditSection').addEventListener('click', function () { openModal('edit'); });
    $('btnDoEdit').addEventListener('click', editSection);

    $('btnCancel').addEventListener('click', function () {
      if (state.abort) state.abort.abort();
    });

    $('btnRecent').addEventListener('click', function () {
      var sec = $('recentSection');
      sec.scrollIntoView({ behavior: 'smooth', block: 'center' });
    });
    $('clearRecent').addEventListener('click', function () {
      localStorage.removeItem('oda.recent');
      renderRecent();
    });
    $('brandLink').addEventListener('click', function (e) {
      e.preventDefault();
      show('home');
    });
  }

  /* start */
  loadSettings();
  bind();
  updateCount();
  setType('docx');
  setPurpose('report');
  renderRecent();
  updateKeyHint();
  if (!state.api.key) {
    setTimeout(function () {
      if (!state.api.key) toast('AI를 연결하면 실제 내용으로 만들 수 있습니다', '설정에서 API 키를 넣어 주세요 · 지금도 템플릿 초안은 만들 수 있습니다');
    }, 1200);
  }
})();
