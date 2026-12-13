/* ==========================================================================
   오피스 문서 에이전트 · attachments.js
   첨부 파일을 브라우저 안에서만 읽는다. 업로드 없음(서버 없음).
   · txt/md/csv/json : 텍스트 그대로
   · docx/pptx/xlsx  : zip 해제(DecompressionStream) 후 XML에서 문단·셀·슬라이드 텍스트
   · pdf             : 벤더링한 pdf.js로 텍스트 레이어 추출
   · png/jpg         : 문서에 삽입할 이미지로 보관(텍스트 추출 없음)
   ========================================================================== */
(function (global) {
  'use strict';

  var MAX_FILE = 20 * 1024 * 1024;
  var MAX_FILES = 10;

  function decoder() { return new TextDecoder('utf-8'); }

  async function unzip(buffer) {
    var dv = new DataView(buffer);
    var eocd = -1;
    var min = Math.max(0, buffer.byteLength - 66000);
    for (var i = buffer.byteLength - 22; i >= min; i--) {
      if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('zip 구조를 찾지 못했습니다');
    var count = dv.getUint16(eocd + 10, true);
    var cdOffset = dv.getUint32(eocd + 16, true);
    var entries = {};
    var p = cdOffset;
    for (var k = 0; k < count; k++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      var method = dv.getUint16(p + 10, true);
      var compSize = dv.getUint32(p + 20, true);
      var nameLen = dv.getUint16(p + 28, true);
      var extraLen = dv.getUint16(p + 30, true);
      var commentLen = dv.getUint16(p + 32, true);
      var localOff = dv.getUint32(p + 42, true);
      var name = decoder().decode(new Uint8Array(buffer, p + 46, nameLen));
      var lnameLen = dv.getUint16(localOff + 26, true);
      var lextraLen = dv.getUint16(localOff + 28, true);
      var start = localOff + 30 + lnameLen + lextraLen;
      entries[name] = { method: method, raw: new Uint8Array(buffer, start, compSize) };
      p += 46 + nameLen + extraLen + commentLen;
    }
    return entries;
  }

  async function entryText(entry) {
    if (!entry) return null;
    if (entry.method === 0) return decoder().decode(entry.raw);
    if (typeof DecompressionStream === 'undefined') throw new Error('이 브라우저는 압축 해제를 지원하지 않습니다');
    var stream = new Blob([entry.raw]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    var buf = await new Response(stream).arrayBuffer();
    return decoder().decode(buf);
  }

  function parseXml(text) {
    return new DOMParser().parseFromString(text, 'application/xml');
  }

  function textOf(node) {
    return node ? (node.textContent || '') : '';
  }

  async function readDocx(entries) {
    var xml = await entryText(entries['word/document.xml']);
    if (!xml) throw new Error('document.xml이 없습니다');
    var doc = parseXml(xml);
    var out = [];
    var body = doc.getElementsByTagName('w:body')[0] || doc.documentElement;
    var blocks = body.getElementsByTagName('*');
    /* 문서 순서대로 문단과 표를 읽는다 */
    function walk(node) {
      for (var i = 0; i < node.childNodes.length; i++) {
        var ch = node.childNodes[i];
        if (ch.nodeType !== 1) continue;
        var tag = ch.tagName;
        if (tag === 'w:p') {
          var t = '';
          var runs = ch.getElementsByTagName('w:t');
          for (var r = 0; r < runs.length; r++) t += textOf(runs[r]);
          if (t.trim()) out.push(t.trim());
        } else if (tag === 'w:tbl') {
          var rows = ch.getElementsByTagName('w:tr');
          for (var ri = 0; ri < rows.length; ri++) {
            var cells = rows[ri].getElementsByTagName('w:tc');
            var line = [];
            for (var ci = 0; ci < cells.length; ci++) {
              var ct = '';
              var tr = cells[ci].getElementsByTagName('w:t');
              for (var x = 0; x < tr.length; x++) ct += textOf(tr[x]);
              line.push(ct.trim());
            }
            if (line.join('').trim()) out.push(line.join(' | '));
          }
        } else if (tag === 'w:body' || tag === 'w:sdt' || tag === 'w:sdtContent') {
          walk(ch);
        }
      }
    }
    walk(body);
    return { text: out.join('\n'), blocks: out.length };
  }

  async function readPptx(entries) {
    var names = Object.keys(entries).filter(function (n) { return /^ppt\/slides\/slide\d+\.xml$/.test(n); });
    names.sort(function (a, b) {
      return parseInt(a.match(/(\d+)/)[1], 10) - parseInt(b.match(/(\d+)/)[1], 10);
    });
    if (!names.length) throw new Error('슬라이드를 찾지 못했습니다');
    var out = [];
    for (var i = 0; i < names.length; i++) {
      var xml = await entryText(entries[names[i]]);
      var doc = parseXml(xml);
      var paras = doc.getElementsByTagName('a:p');
      var lines = [];
      for (var p = 0; p < paras.length; p++) {
        var t = '';
        var texts = paras[p].getElementsByTagName('a:t');
        for (var k = 0; k < texts.length; k++) t += textOf(texts[k]);
        if (t.trim()) lines.push(t.trim());
      }
      if (lines.length) out.push('[슬라이드 ' + (i + 1) + '] ' + lines.join(' / '));
    }
    return { text: out.join('\n'), blocks: out.length };
  }

  async function readXlsx(entries) {
    var shared = [];
    var sxml = await entryText(entries['xl/sharedStrings.xml']);
    if (sxml) {
      var sdoc = parseXml(sxml);
      var sis = sdoc.getElementsByTagName('si');
      for (var i = 0; i < sis.length; i++) {
        var t = sis[i].getElementsByTagName('t');
        var v = '';
        for (var k = 0; k < t.length; k++) v += textOf(t[k]);
        shared.push(v);
      }
    }
    var wbXml = await entryText(entries['xl/workbook.xml']);
    var sheetNames = [];
    if (wbXml) {
      var wb = parseXml(wbXml);
      var sh = wb.getElementsByTagName('sheet');
      for (var s = 0; s < sh.length; s++) sheetNames.push(sh[s].getAttribute('name') || ('시트' + (s + 1)));
    }
    var names = Object.keys(entries).filter(function (n) { return /^xl\/worksheets\/sheet\d+\.xml$/.test(n); });
    names.sort(function (a, b) { return parseInt(a.match(/(\d+)/)[1], 10) - parseInt(b.match(/(\d+)/)[1], 10); });
    var out = [];
    for (var n = 0; n < names.length; n++) {
      var xml = await entryText(entries[names[n]]);
      var doc = parseXml(xml);
      var rows = doc.getElementsByTagName('row');
      var lines = [];
      for (var r = 0; r < rows.length && lines.length < 200; r++) {
        var cells = rows[r].getElementsByTagName('c');
        var vals = [];
        for (var c = 0; c < cells.length; c++) {
          var cell = cells[c];
          var type = cell.getAttribute('t');
          var vEl = cell.getElementsByTagName('v')[0];
          var isEl = cell.getElementsByTagName('t')[0];
          var val = '';
          if (type === 's' && vEl) val = shared[parseInt(textOf(vEl), 10)] || '';
          else if (type === 'inlineStr' && isEl) val = textOf(isEl);
          else if (vEl) val = textOf(vEl);
          if (val !== '') vals.push(val);
        }
        if (vals.length) lines.push(vals.join(' | '));
      }
      out.push('[' + (sheetNames[n] || ('시트 ' + (n + 1))) + ']\n' + lines.join('\n'));
    }
    return { text: out.join('\n\n'), blocks: out.length };
  }

  async function readPdf(buffer) {
    if (!global.pdfjsLib) throw new Error('PDF 엔진을 불러오지 못했습니다');
    global.pdfjsLib.GlobalWorkerOptions.workerSrc = 'assets/vendor/pdf.worker.min.js';
    var pdf = await global.pdfjsLib.getDocument({ data: new Uint8Array(buffer) }).promise;
    var pages = [];
    var maxPages = Math.min(pdf.numPages, 30);
    for (var i = 1; i <= maxPages; i++) {
      var page = await pdf.getPage(i);
      var content = await page.getTextContent();
      var line = content.items.map(function (it) { return it.str; }).join(' ').replace(/\s+/g, ' ').trim();
      if (line) pages.push('[p' + i + '] ' + line);
    }
    if (!pages.length) throw new Error('이미지 PDF라 텍스트를 읽지 못했습니다(OCR은 지원하지 않습니다)');
    return { text: pages.join('\n'), blocks: pages.length, pages: pdf.numPages };
  }

  function parseCsv(text) {
    var lines = text.split(/\r?\n/).filter(function (l) { return l.trim(); }).slice(0, 300);
    return lines.join('\n');
  }

  function readImage(file) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () {
        var img = new Image();
        img.onload = function () {
          resolve({ dataUrl: fr.result, w: img.naturalWidth, h: img.naturalHeight });
        };
        img.onerror = function () { resolve({ dataUrl: fr.result, w: 0, h: 0 }); };
        img.src = fr.result;
      };
      fr.onerror = function () { reject(new Error('이미지를 읽지 못했습니다')); };
      fr.readAsDataURL(file);
    });
  }

  function ext(name) {
    var m = /\.([a-z0-9]+)$/i.exec(name || '');
    return m ? m[1].toLowerCase() : '';
  }

  /* 파일 하나 → {name,size,kind,text,chars,images,error} */
  async function read(file) {
    var name = file.name || 'file';
    var e = ext(name);
    var base = { name: name, size: file.size, kind: e, text: '', chars: 0, images: [], error: null };
    if (file.size > MAX_FILE) {
      base.error = '20MB를 넘습니다';
      return base;
    }
    try {
      if (e === 'txt' || e === 'md' || e === 'json') {
        base.text = await file.text();
      } else if (e === 'csv') {
        base.text = parseCsv(await file.text());
      } else if (e === 'docx' || e === 'pptx' || e === 'xlsx') {
        var buf = await file.arrayBuffer();
        var entries = await unzip(buf);
        var r = e === 'docx' ? await readDocx(entries) : e === 'pptx' ? await readPptx(entries) : await readXlsx(entries);
        base.text = r.text;
        base.blocks = r.blocks;
      } else if (e === 'pdf') {
        base.text = (await readPdf(await file.arrayBuffer())).text;
      } else if (e === 'png' || e === 'jpg' || e === 'jpeg' || /^image\//.test(file.type)) {
        var im = await readImage(file);
        base.images.push({ name: name, dataUrl: im.dataUrl, w: im.w, h: im.h });
        base.text = '';
      } else {
        base.error = '지원하지 않는 형식입니다';
        return base;
      }
      base.text = String(base.text || '').slice(0, 60000);
      base.chars = base.text.length;
      if (!base.chars && !base.images.length) base.error = '텍스트를 찾지 못했습니다';
    } catch (err) {
      base.error = (err && err.message) ? err.message : '읽지 못했습니다';
    }
    return base;
  }

  global.Attachments = { read: read, MAX_FILE: MAX_FILE, MAX_FILES: MAX_FILES };
})(typeof window !== 'undefined' ? window : globalThis);
