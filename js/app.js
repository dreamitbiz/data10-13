/* 불량 제품 파악 — 화면 (자료 넣기 · ① 업로드 점검 · ② 판독 · ③ 합불 결과 · ④ AI 요약 · ⑤ 스펙 기준표 · 설정)
   계산은 js/logic.js(QCLogic), 저장은 js/store.js(QCStore), AI 연결은 js/ai-endpoint.js · js/ai-panel.js.
   뼈대(사이드바 · 표 · 알림 · AI 패널)는 data10-11, PDF 열기(pdf.js)는 data10-03 에서 가져왔습니다. */
(function () {
  'use strict';
  var L = window.QCLogic, S = window.QCStore, SM = window.QCSample, E = window.AIEndpoint, AIP = window.AIPanel, XLSX = window.XLSX;
  /* 판 맞추기 — 브라우저가 옛 logic.js 와 새 app.js 를 섞어 쓰면(Pages 캐시) 버튼과 결과가 어긋날 수 있어, 섞였으면 계산하지 않고 새로고침을 안내합니다.
     판은 scripts/bump-version.mjs 로 index.html(?v=) · logic.js 와 함께 올립니다. */
  var APP_VERSION = '2026-10-27.1';
  if (!L || L.VERSION !== APP_VERSION) {
    var m0 = document.getElementById('main') || document.body;
    m0.innerHTML = '<section class="card" id="versionMismatch"><h1>새 판이 나왔습니다 — 새로고침(Ctrl+F5)해 주세요</h1><p class="alert warn">이 브라우저가 옛 파일과 새 파일을 섞어 불러왔습니다(js/logic.js ' +
      (L && L.VERSION ? L.VERSION : '옛 판') + ' · 화면 ' + APP_VERSION + '). 이대로 계산하면 버튼과 결과가 어긋날 수 있어 멈췄습니다.</p>' +
      '<p>Windows 는 <b>Ctrl+F5</b>, Mac 은 <b>Cmd+Shift+R</b> 을 한 번 눌러 주세요. 쌓아 둔 자료는 지워지지 않습니다.</p></section>';
    return;
  }
  (function () { var ft = document.querySelector('.site-footer .inner') || document.querySelector('.site-footer'); if (!ft) return; var s = document.createElement('span'); s.className = 'ver'; s.textContent = ' · 판 ' + APP_VERSION; ft.appendChild(s); })();
  var db = S.loadDb();
  var ui = { cur: '', page: 1, zoom: 'fit', fileFilter: 'todo', checkFilter: 'all', drawMask: false, aiText: '', aiParsed: null, lowConf: [], pendPlan: null, pendSpec: null, errors: [] };
  var main = document.getElementById('main');

  /* ── 작은 도구 ───────────────────────────── */
  function h(tag, attrs) {
    var e = document.createElement(tag);
    if (attrs) Object.keys(attrs).forEach(function (k) {
      var v = attrs[k];
      if (v == null || v === false) return;
      if (k === 'class') e.className = v;
      else if (k === 'value') e.value = v;
      else if (k.slice(0, 2) === 'on' && typeof v === 'function') e.addEventListener(k.slice(2), v);
      else if (v === true) e.setAttribute(k, '');
      else e.setAttribute(k, v);
    });
    for (var i = 2; i < arguments.length; i++) add(e, arguments[i]);
    return e;
  }
  function add(e, c) {
    if (c == null || c === false) return;
    if (Array.isArray(c)) { c.forEach(function (x) { add(e, x); }); return; }
    e.appendChild(typeof c === 'object' ? c : document.createTextNode(String(c)));
  }
  function fld(label, control, hint) { return h('label', { class: 'field' }, h('span', null, label), control, hint ? h('small', { class: 'hint' }, hint) : null); }
  var toastTimer = null;
  function toast(msg, err) {
    var t = document.getElementById('toast');
    t.textContent = msg; t.className = 'toast' + (err ? ' error' : ''); t.hidden = false;
    clearTimeout(toastTimer); toastTimer = setTimeout(function () { t.hidden = true; }, 4000);
  }
  function save() {
    var ok = S.saveDb(db);
    document.getElementById('storeNote').textContent = ok ? '이 브라우저에 저장됨 · ' + S.sizeKb() + 'KB' : '저장 안 됨(브라우저 저장소가 막혔거나 가득 참) — 설정에서 JSON 백업을 받아 두세요';
    return ok;
  }
  function download(name, blob) {
    var a = h('a', { href: URL.createObjectURL(blob), download: name });
    document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }
  function copyText(t) {
    function fallback() { var ta = h('textarea'); ta.value = t; document.body.appendChild(ta); ta.select(); try { document.execCommand('copy'); toast('복사했습니다.'); } catch (e) { toast('복사하지 못했습니다. 직접 선택해 복사해 주세요.', true); } ta.remove(); }
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(t).then(function () { toast('복사했습니다.'); }, fallback); else fallback();
  }
  function stamp() { var d = new Date(); function p(n) { return (n < 10 ? '0' : '') + n; } return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes()); }
  function nowText() { var d = new Date(); function p(n) { return (n < 10 ? '0' : '') + n; } return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + ' ' + p(d.getHours()) + ':' + p(d.getMinutes()); }
  function pageHead(stage, title, lead, right) {
    return h('div', { class: 'page-head' }, h('div', { class: 'titles' }, h('div', { class: 'stage' }, stage), h('h1', null, title), lead ? h('p', { class: 'lead' }, lead) : null), right || null);
  }
  function tile(k, v, sub, cls) { return h('div', { class: 'tile' }, h('div', { class: 'k' }, k), h('div', { class: 'v' + (cls ? ' ' + cls : '') }, v), sub ? h('div', { class: 'note' }, sub) : null); }
  function table(head, rows, opts) {
    opts = opts || {};
    var t = h('table', { class: 'list' + (opts.cls ? ' ' + opts.cls : '') });
    var tr = h('tr');
    head.forEach(function (x, i) { tr.appendChild(h('th', { class: opts.num && opts.num[i] ? 'num' : null, scope: 'col' }, x)); });
    t.appendChild(h('thead', null, tr));
    var tb = h('tbody');
    rows.forEach(function (r) {
      var row = h('tr', { class: r.cls || null });
      (r.cells || r).forEach(function (x, i) { row.appendChild(h('td', { class: ((opts.num && opts.num[i] ? 'num ' : '') + (opts.nw && opts.nw.indexOf(i) >= 0 ? 'nw' : '')).trim() || null }, x)); });
      tb.appendChild(row);
    });
    t.appendChild(tb);
    return h('div', { class: 'table-wrap' }, t);
  }
  function st(status, text) { return h('span', { class: 'st ' + status }, text || L.VERDICT_LABEL[status] || status); }
  var pct = function (v) { return L.pctText(v, 1); };
  function settings() { return L.cleanSettings(db.settings); }
  function rec() { return L.reconcile(db.plan, db.files, db.readings, db.specs, db.settings); }
  function fileById(id) { return db.files.filter(function (f) { return f.id === id; })[0] || null; }
  function emptyNotice(what) {
    return h('section', { class: 'card empty' },
      h('p', null, what || '아직 넣은 자료가 없습니다.'),
      h('p', null, '검사 예정 목록 · 스펙 기준표 · 검사표 PDF 를 넣거나, 가상 샘플로 먼저 둘러봐 주세요.'),
      h('div', { class: 'btn-row', style: 'justify-content:center' },
        h('a', { class: 'btn btn-primary', href: '#/import' }, '자료 넣기로'),
        h('button', { type: 'button', class: 'btn', onclick: loadSample }, '샘플로 시작')));
  }

  /* ── 샘플 ───────────────────────────────── */
  function loadSample() {
    if ((db.plan.length || db.files.length) && !db.sample && !confirm('지금 자료를 지우고 가상 샘플을 불러올까요?')) return;
    var d = L.emptyDb();
    d.plan = SM.plan.map(function (p) { return Object.assign({}, p); });
    d.specs = SM.specs.map(function (s) { return Object.assign({}, s); });
    d.planFile = '검사예정목록_샘플.xlsx'; d.specFile = '스펙기준표_샘플.xlsx';
    d.files = SM.files.map(function (f) { return { id: L.fileId(f.name, f.size), name: f.name, size: f.size, at: '샘플', sample: true, hasPdf: true }; });
    SM.files.forEach(function (f) { var r = SM.readings[f.name]; if (r) d.readings[L.fileId(f.name, f.size)] = JSON.parse(JSON.stringify(r)); });
    d.masks = SM.masks.map(function (m) { return Object.assign({}, m); });
    d.settings = L.cleanSettings({ nameRule: SM.nameRule });
    d.sample = true;
    db = d; ui.cur = ''; ui.aiParsed = null; ui.aiText = '';
    S.clearPdf(); docCache = {}; canvasCache = {}; save();
    toast('가상 샘플을 불러왔습니다 — 예정 33로트 · 검사표 PDF 32개(8~9월은 판독 끝, 10월은 판독 대기).');
    if (location.hash === '#/check') render(); else location.hash = '#/check';
  }

  /* ── pdf.js · PDF 바이트 ────────────────────── */
  // file:// 에서는 브라우저가 Worker 를 막으므로 worker 스크립트를 일반 스크립트로 먼저 넣어 화면 스레드에서 돌게 합니다(data10-03 과 같은 방식).
  var scriptWait = {};
  function loadScript(src, test) {
    if (test()) return Promise.resolve();
    if (scriptWait[src]) return scriptWait[src];
    scriptWait[src] = new Promise(function (res, rej) {
      var s = document.createElement('script'); s.src = src;
      s.onload = function () { res(); };
      s.onerror = function () { delete scriptWait[src]; rej(new Error(src + ' 를 불러오지 못했습니다. 폴더째 받았는지 확인해 주세요.')); };
      document.head.appendChild(s);
    });
    return scriptWait[src];
  }
  function withPdfLib() {
    return loadScript('vendor/pdfjs/pdf.worker.min.js', function () { return !!window.pdfjsWorker; })
      .then(function () { return loadScript('vendor/pdfjs/pdf.min.js', function () { return !!window.pdfjsLib; }); })
      .then(function () { window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'vendor/pdfjs/pdf.worker.min.js'; return window.pdfjsLib; });
  }
  function b64bytes(b64) { var s = atob(b64), a = new Uint8Array(s.length); for (var i = 0; i < s.length; i++) a[i] = s.charCodeAt(i); return a; }
  function pdfBytes(f) {
    if (f.sample) return loadScript('js/sample-pdfs.js?v=' + APP_VERSION, function () { return !!window.QCSamplePdfs; }).then(function () { var b = window.QCSamplePdfs[f.name]; return b ? b64bytes(b) : null; });
    return S.getPdf(f.id);
  }
  var docCache = {}, canvasCache = {};
  function openDoc(f) {
    if (docCache[f.id]) return docCache[f.id];
    docCache[f.id] = Promise.all([withPdfLib(), pdfBytes(f)]).then(function (x) {
      if (!x[1]) throw new Error('nobytes');
      return x[0].getDocument({ data: x[1].slice ? x[1].slice() : x[1], isEvalSupported: false, disableFontFace: false, verbosity: 0 }).promise;
    });
    docCache[f.id].catch(function () { delete docCache[f.id]; });
    return docCache[f.id];
  }
  /* 쪽 그림 — width 픽셀 폭 */
  function pageCanvas(f, n, width) {
    var k = f.id + '#' + n + '@' + width;
    if (canvasCache[k]) return canvasCache[k];
    canvasCache[k] = openDoc(f).then(function (pdf) {
      return pdf.getPage(Math.min(n, pdf.numPages)).then(function (page) {
        var vp0 = page.getViewport({ scale: 1 }), vp = page.getViewport({ scale: width / vp0.width });
        var c = document.createElement('canvas'); c.width = Math.round(vp.width); c.height = Math.round(vp.height);
        var g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height);
        return page.render({ canvasContext: g, viewport: vp }).promise.then(function () { c.dataset.pages = pdf.numPages; return c; });
      });
    });
    canvasCache[k].catch(function () { delete canvasCache[k]; });
    return canvasCache[k];
  }
  /* AI 에 보낼 그림 — 가릴 영역을 흰색으로 덮은 JPEG */
  function maskedImage(f, n) {
    return pageCanvas(f, n, 1400).then(function (src) {
      var c = document.createElement('canvas'); c.width = src.width; c.height = src.height;
      var g = c.getContext('2d'); g.drawImage(src, 0, 0);
      g.fillStyle = '#fff';
      (db.masks || []).forEach(function (m) { g.fillRect(m.x * c.width, m.y * c.height, m.w * c.width, m.h * c.height); });
      return c;
    });
  }

  /* ── 자료 넣기 ───────────────────────────── */
  function readXlsx(file) {
    return new Promise(function (res, rej) {
      var fr = new FileReader();
      fr.onload = function () {
        try {
          var wb = XLSX.read(new Uint8Array(fr.result), { type: 'array', cellDates: true });
          res(wb.SheetNames.map(function (n) { return { name: n, aoa: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }) }; }));
        } catch (e) { rej(new Error(file.name + ': 엑셀로 읽지 못했습니다(' + e.message + ')')); }
      };
      fr.onerror = function () { rej(new Error(file.name + ': 파일을 읽지 못했습니다.')); };
      fr.readAsArrayBuffer(file);
    });
  }
  function pickSheet(sheets, fields) {
    var best = sheets[0], score = -1;
    sheets.forEach(function (s) { var d = L.detectColumns(s.aoa, fields); var sc = Object.keys(d.map).length - d.missing.length * 3; if (sc > score) { score = sc; best = s; } });
    return best;
  }
  function loadTable(kind, file) {
    var fields = kind === 'plan' ? L.PLAN_FIELDS : L.SPEC_FIELDS;
    readXlsx(file).then(function (sheets) {
      var sh = pickSheet(sheets, fields);
      var p = { kind: kind, file: file.name, sheets: sheets, sheet: sh.name, override: {} };
      parsePending(p);
      if (kind === 'plan') ui.pendPlan = p; else ui.pendSpec = p;
      render();
    }, function (e) { toast(e.message, true); });
  }
  function parsePending(p) {
    var sh = p.sheets.filter(function (s) { return s.name === p.sheet; })[0];
    p.result = p.kind === 'plan' ? L.parsePlan(sh.aoa, p.override) : L.parseSpec(sh.aoa, p.override);
    p.aoa = sh.aoa;
  }
  function pendingCard(p) {
    var fields = p.kind === 'plan' ? L.PLAN_FIELDS : L.SPEC_FIELDS, det = p.result.det, hdr = det.header;
    var sheetSel = h('select', { 'aria-label': '시트' }, p.sheets.map(function (s) { return h('option', { value: s.name, selected: s.name === p.sheet }, s.name); }));
    sheetSel.addEventListener('change', function () { p.sheet = sheetSel.value; p.override = {}; parsePending(p); render(); });
    var grid = h('div', { class: 'map-grid' });
    fields.forEach(function (f) {
      var sel = h('select', { 'aria-label': f.label + ' 열' }, h('option', { value: '' }, '(없음)'));
      hdr.forEach(function (t, i) { sel.appendChild(h('option', { value: String(i), selected: det.map[f.id] === i }, (t || '(빈 머리)') + ' — ' + XLSX.utils.encode_col(i) + '열')); });
      sel.addEventListener('change', function () { p.override[f.id] = sel.value === '' ? null : +sel.value; parsePending(p); render(); });
      grid.appendChild(h('div', { class: 'map-row' + (f.req && det.map[f.id] == null ? ' missing' : '') }, h('span', { class: 'col' }, f.label, f.req ? h('span', { class: 'req' }, ' 필수') : null), sel));
    });
    var ok = !det.missing.length && p.result.rows.length;
    var preview = p.kind === 'plan'
      ? table(['예정일', '품번', '품명', '로트', '수량'], p.result.rows.slice(0, 6).map(function (r) { return [r.date || '(날짜 없음)', r.part, r.name, r.lot, r.qty == null ? '' : r.qty]; }))
      : table(['품번', '검사 항목', '기준', '판정 방식'], p.result.rows.slice(0, 8).map(function (r) { return [r.part, r.item, L.specText(r), r.kind === 'okng' ? 'OK/NG' : '수치']; }));
    return h('section', { class: 'card' },
      h('h2', null, (p.kind === 'plan' ? '검사 예정 목록' : '스펙 기준표') + ' 확인 — ' + p.file),
      h('div', { class: 'form-grid' }, fld('시트', sheetSel), h('p', { class: 'note span-all', style: 'margin:0' }, '머리행: ' + (det.headerRow + 1) + '번째 줄 · 읽은 줄 ' + p.result.rows.length + '개')),
      h('h3', { style: 'margin-top:14px' }, '열 연결 (자동으로 찾은 것 — 다르면 골라 주세요)'), grid,
      det.missing.length ? h('p', { class: 'alert warn' }, '필수 칸을 찾지 못했습니다: ' + det.missing.join(', ')) : null,
      p.result.warnings.length ? h('details', { class: 'warn-list' }, h('summary', null, '알림 ' + p.result.warnings.length + '건'), h('ul', null, p.result.warnings.slice(0, 60).map(function (w) { return h('li', null, (w.row ? w.row + '행: ' : '') + (w.msg || w)); }))) : null,
      h('h3', { style: 'margin-top:14px' }, '미리 보기'), preview,
      h('div', { class: 'btn-row', style: 'margin-top:12px' },
        h('button', { type: 'button', class: 'btn btn-primary', disabled: !ok, onclick: function () {
          if (db.sample) { if (!confirm('지금은 가상 샘플입니다. 샘플을 모두 지우고 이 엑셀로 시작할까요?')) return; var keepP = ui.pendPlan, keepS = ui.pendSpec; db = L.emptyDb(); S.clearPdf(); docCache = {}; canvasCache = {}; ui.pendPlan = keepP; ui.pendSpec = keepS; }
          if (p.kind === 'plan') { db.plan = p.result.rows; db.planFile = p.file; ui.pendPlan = null; }
          else { db.specs = p.result.rows.map(function (r) { var o = Object.assign({}, r); delete o.error; return o; }); db.specFile = p.file; ui.pendSpec = null; }
          save(); toast('반영했습니다.'); render();
        } }, '이 내용으로 바꾸기'),
        h('button', { type: 'button', class: 'btn', onclick: function () { if (p.kind === 'plan') ui.pendPlan = null; else ui.pendSpec = null; render(); } }, '취소')));
  }
  function addPdfs(list) {
    var files = Array.prototype.slice.call(list || []).filter(function (f) { return /\.pdf$/i.test(f.name); });
    var skipped = Array.prototype.slice.call(list || []).length - files.length;
    if (!files.length) { toast('PDF 파일이 없습니다.', true); return; }
    if (db.sample) { if (!confirm('지금은 가상 샘플입니다. 샘플을 지우고 내 PDF 로 시작할까요? (예정 목록·기준표도 함께 지워집니다)')) return; db = L.emptyDb(); db.cleared = true; S.clearPdf(); docCache = {}; canvasCache = {}; }
    var added = 0, dup = 0;
    var jobs = files.map(function (f) {
      var id = L.fileId(f.name, f.size);
      if (fileById(id)) { dup++; return Promise.resolve(); }
      return f.arrayBuffer().then(function (buf) {
        return S.putPdf(id, new Uint8Array(buf)).then(function (stored) {
          db.files.push({ id: id, name: f.name, size: f.size, at: nowText(), hasPdf: true, stored: stored });
          added++;
        });
      });
    });
    Promise.all(jobs).then(function () {
      db.files.sort(function (a, b) { return a.name < b.name ? -1 : 1; });
      save(); render();
      toast('PDF ' + added + '개를 넣었습니다' + (dup ? ' · 이미 있는 ' + dup + '개는 건너뜀' : '') + (skipped ? ' · PDF 아닌 파일 ' + skipped + '개 건너뜀' : '') + '.');
    }, function (e) { toast('PDF 를 넣지 못했습니다: ' + e.message, true); });
  }
  function addNameList(text) {
    var names = String(text || '').split(/\r?\n/).map(function (s) { return s.replace(/^.*[\\/]/, '').trim(); }).filter(function (s) { return /\.pdf$/i.test(s); });
    if (!names.length) { toast('「.pdf」 로 끝나는 이름이 없습니다.', true); return; }
    if (db.sample) { if (!confirm('지금은 가상 샘플입니다. 샘플을 지우고 이 목록으로 시작할까요?')) return; db = L.emptyDb(); db.cleared = true; S.clearPdf(); docCache = {}; canvasCache = {}; }
    var n = 0;
    names.forEach(function (nm) { var id = L.fileId(nm, 0); if (!fileById(id) && !db.files.some(function (f) { return f.name === nm; })) { db.files.push({ id: id, name: nm, size: 0, at: nowText(), hasPdf: false }); n++; } });
    save(); render(); toast('파일 이름 ' + n + '개를 넣었습니다(PDF 내용은 없음 — 업로드 점검만 됩니다).');
  }
  function pageImport() {
    var c = rec().counts;
    var planIn = h('input', { type: 'file', accept: '.xlsx,.xls,.csv' }); planIn.addEventListener('change', function () { if (planIn.files[0]) loadTable('plan', planIn.files[0]); planIn.value = ''; });
    var specIn = h('input', { type: 'file', accept: '.xlsx,.xls,.csv' }); specIn.addEventListener('change', function () { if (specIn.files[0]) loadTable('spec', specIn.files[0]); specIn.value = ''; });
    var pdfIn = h('input', { type: 'file', accept: '.pdf,application/pdf', multiple: true }); pdfIn.addEventListener('change', function () { addPdfs(pdfIn.files); pdfIn.value = ''; });
    var dirIn = h('input', { type: 'file', webkitdirectory: true, multiple: true }); dirIn.addEventListener('change', function () { addPdfs(dirIn.files); dirIn.value = ''; });
    var drop = h('div', { class: 'drop' }, h('span', null, 'PDF 를 여기에 끌어 놓거나'), h('label', { class: 'btn btn-primary' }, pdfIn, 'PDF 여러 개 고르기'), h('label', { class: 'btn' }, dirIn, '폴더째 고르기'));
    drop.addEventListener('dragover', function (e) { e.preventDefault(); drop.classList.add('over'); });
    drop.addEventListener('dragleave', function () { drop.classList.remove('over'); });
    drop.addEventListener('drop', function (e) { e.preventDefault(); drop.classList.remove('over'); addPdfs(e.dataTransfer.files); });
    var names = h('textarea', { rows: 4, placeholder: 'QP-1001_A2608-01_20260803.pdf\nQP-2040_A2608-02_20260804.pdf\n…', 'aria-label': '파일 이름 목록' });
    function done(ok, text) { return ok ? h('span', { class: 'done' }, text) : null; }
    return [
      pageHead('자료 넣기', '검사 예정 목록 · 스펙 기준표 · 검사표 PDF', '세 가지를 넣으면 업로드 누락을 찾고(①), 검사표를 보며 값을 옮겨(②), 합불을 판정합니다(③). 파일은 이 브라우저 안에서만 읽습니다.',
        h('div', { class: 'btn-row' }, h('button', { type: 'button', class: 'btn btn-primary', onclick: loadSample }, '샘플로 시작'))),
      h('div', { class: 'steps-row', style: 'margin-bottom:20px' },
        h('section', { class: 'step-card' }, h('h3', null, '1. 검사 예정 목록', done(db.plan.length, db.plan.length + '로트')),
          h('p', { class: 'note' }, '생산·출하 계획 엑셀에서 「언제 · 어떤 품번 · 어떤 로트를 검사해야 하는지」를 읽습니다. 열: 예정일(생산일) · 품번 · 로트(있으면) · 품명 · 수량.'),
          db.planFile ? h('p', { class: 'note' }, '지금: ' + db.planFile) : null,
          h('label', { class: 'btn' }, planIn, '엑셀 고르기')),
        h('section', { class: 'step-card' }, h('h3', null, '2. 스펙 기준표', done(db.specs.length, db.specs.length + '항목')),
          h('p', { class: 'note' }, '품번별 검사 항목과 하한 · 상한(또는 기준값 ± 공차) · 단위. 외관처럼 OK/NG 로 보는 항목은 판정 방식을 「OK/NG」로 적어 주세요. ⑤ 화면에서 직접 고칠 수도 있습니다.'),
          db.specFile ? h('p', { class: 'note' }, '지금: ' + db.specFile) : null,
          h('label', { class: 'btn' }, specIn, '엑셀 고르기')),
        h('section', { class: 'step-card' }, h('h3', null, '3. 검사표 PDF', done(db.files.length, db.files.length + '개')),
          h('p', { class: 'note' }, '공유폴더의 검사표 PDF 를 여러 개(또는 폴더째) 넣습니다. 파일 이름에서 품번 · 로트 · 날짜를 읽습니다(규칙: ' + settings().nameRule + ' — ① 화면이나 설정에서 바꿈).'),
          h('a', { class: 'btn', href: '#/check' }, '① 업로드 점검으로'))),
      ui.pendPlan ? pendingCard(ui.pendPlan) : null,
      ui.pendSpec ? pendingCard(ui.pendSpec) : null,
      h('section', { class: 'card' }, h('h2', null, '검사표 PDF 넣기'), drop,
        h('details', null, h('summary', null, 'PDF 없이 「파일 이름 목록」만 넣기 (업로드 점검만)'),
          h('p', { class: 'note' }, '공유폴더가 커서 PDF 를 다 옮기기 어려우면, 폴더의 파일 이름만 한 줄에 하나씩 붙여 넣어도 업로드 누락 · 중복 · 이름 어긋남은 찾을 수 있습니다. (윈도 탐색기: 파일을 모두 고른 뒤 Shift + 오른쪽 단추 → 「경로로 복사」)'),
          names, h('div', { class: 'btn-row', style: 'margin-top:8px' }, h('button', { type: 'button', class: 'btn', onclick: function () { addNameList(names.value); } }, '이름 목록 넣기'))),
        db.files.length ? h('details', { style: 'margin-top:8px' }, h('summary', null, '넣은 파일 ' + db.files.length + '개'),
          table(['파일', '크기', 'PDF', '넣은 때', ''], db.files.map(function (f) {
            return [f.name, f.size ? Math.round(f.size / 1024) + 'KB' : '-', f.hasPdf ? '있음' : '이름만', f.at,
              h('button', { type: 'button', class: 'btn btn-sm', onclick: function () { db.files = db.files.filter(function (x) { return x !== f; }); delete db.readings[f.id]; S.delPdf(f.id); save(); render(); } }, '빼기')];
          }), { num: [0, 1, 0, 0, 0] })) : null),
      db.plan.length || db.files.length ? h('section', { class: 'card' }, h('h2', null, '지금 상태'),
        h('p', null, '예정 ' + c.plan + '로트 · PDF ' + c.files + '개 → 합격 ' + c.pass + ' · 불합격 ' + c.fail + ' · 보류 ' + c.hold + ' · 판독 대기 ' + c.wait + ' · 업로드 누락 ' + c.missing),
        h('div', { class: 'btn-row' }, h('a', { class: 'btn btn-primary', href: '#/check' }, '① 업로드 점검'), h('a', { class: 'btn', href: '#/read' }, '② 판독'), h('a', { class: 'btn', href: '#/result' }, '③ 합불 결과'))) : null
    ];
  }

  /* ── ① 업로드 점검 ───────────────────────── */
  function ruleCard(compact) {
    var s = settings();
    var rule = h('input', { value: s.nameRule, spellcheck: 'false', 'aria-label': '파일 이름 규칙' });
    var by = h('select', { 'aria-label': '짝 짓는 기준' }, [['lot', '로트로 짝 짓기'], ['partDate', '품번 + 날짜로 짝 짓기(로트가 없을 때)']].map(function (o) { return h('option', { value: o[0], selected: s.matchBy === o[0] }, o[1]); }));
    var probs = L.compileRule(rule.value).problems;
    function apply() {
      var pr = L.compileRule(rule.value).problems;
      if (pr.length) { toast(pr[0], true); return; }
      db.settings = L.cleanSettings(Object.assign({}, db.settings, { nameRule: rule.value, matchBy: by.value })); save(); render(); toast('규칙을 바꿨습니다.');
    }
    var ex = db.files.slice(0, 3).map(function (f) {
      var p = L.parseFileName(f.name, s.nameRule);
      return h('li', null, h('span', { class: 'mono' }, f.name), ' → ', p.ok ? '품번 ' + (p.part || '-') + ' · 로트 ' + (p.lot || '-') + ' · 날짜 ' + (p.date || '-') : h('span', { class: 'st fail' }, '규칙과 다름'));
    });
    return h('section', { class: 'card' }, h('h2', null, '파일 이름 규칙'),
      h('div', { class: 'form-grid' },
        fld('규칙', rule, '{품번} {로트} {날짜} {기타} 와 구분 글자(_ - 띄어쓰기)로 적습니다. 날짜는 20260907 · 2026-09-07 · 260907 모두 읽습니다.'),
        fld('짝 짓는 기준', by),
        h('div', { class: 'btn-row', style: 'align-self:end' }, h('button', { type: 'button', class: 'btn btn-primary', onclick: apply }, '규칙 적용'))),
      probs.length ? h('p', { class: 'alert warn' }, probs.join(' ')) : null,
      compact || !ex.length ? null : h('ul', { class: 'note', style: 'margin:10px 0 0' }, ex));
  }
  function statusRows(r) {
    return r.rows.map(function (x) {
      var files = x.files.map(function (f) { return f.file.name; }).join('\n');
      return { cls: x.status === 'fail' ? 'row-fail' : x.status === 'missing' ? 'row-missing' : null,
        cells: [x.plan.date || '-', x.plan.part, x.plan.name || '', x.plan.lot || '-', h('span', { style: 'white-space:pre-line' }, files || '-'), st(x.status),
          x.notes.length ? x.notes.join(' · ') : '',
          x.file && x.file.hasPdf !== false ? h('a', { class: 'btn btn-sm', href: '#/read', onclick: function () { ui.cur = x.file.id; ui.page = 1; } }, x.status === 'wait' ? '판독' : '보기') : ''] };
    });
  }
  function pageCheck() {
    var head0 = pageHead('①', '업로드 점검', '검사 예정 목록과 공유폴더 PDF 를 짝지어, 올라오지 않은 검사표 · 두 번 올린 것 · 이름 규칙이 다른 것 · 예정에 없는 파일을 찾습니다.');
    if (!db.plan.length && !db.files.length) return [head0, emptyNotice()];
    var r = rec(), c = r.counts;
    var filters = [['all', '전체 ' + c.plan], ['missing', '업로드 누락 ' + c.missing], ['wait', '판독 대기 ' + c.wait], ['dup', '중복 ' + c.dupes], ['note', '알림 있음']];
    var rows = r.rows.filter(function (x) {
      if (ui.checkFilter === 'all') return true;
      if (ui.checkFilter === 'dup') return x.files.length > 1;
      if (ui.checkFilter === 'note') return x.notes.length > 0;
      return x.status === ui.checkFilter;
    });
    var rr = { rows: rows };
    return [
      head0,
      !db.plan.length ? h('p', { class: 'alert warn' }, '검사 예정 목록이 없어 「업로드 누락」을 셀 수 없습니다. 자료 넣기에서 예정 목록 엑셀을 넣어 주세요.') : null,
      h('div', { class: 'tiles' },
        tile('검사 예정', c.plan + '로트', db.planFile || ''),
        tile('업로드 누락', c.missing + '로트', '예정인데 PDF 가 없음', c.missing ? 'over' : 'ok'),
        tile('중복 · 이름 어긋남', c.dupes + ' · ' + c.badNames, '같은 로트 여러 개 · 규칙과 다른 이름'),
        tile('예정에 없는 파일', c.extra + '개', '예정 목록과 짝이 없음')),
      ruleCard(),
      h('section', { class: 'card' }, h('h2', null, '예정 로트별 상태'),
        h('div', { class: 'tabs', role: 'group', 'aria-label': '보기' }, filters.map(function (f) {
          return h('button', { type: 'button', 'aria-pressed': ui.checkFilter === f[0] ? 'true' : 'false', onclick: function () { ui.checkFilter = f[0]; render(); } }, f[1]);
        })),
        rows.length ? table(['예정일', '품번', '품명', '로트', '파일', '상태', '알림', ''], statusRows(rr), { nw: [0, 1, 3] }) : h('p', { class: 'note' }, '해당하는 로트가 없습니다.')),
      r.extra.length ? h('section', { class: 'card' }, h('h2', null, '예정에 없는 파일 ' + r.extra.length + '개'),
        h('p', { class: 'note' }, '파일 이름으로 예정 로트를 찾지 못했습니다. 스캔 기본 이름(「스캔_…」)처럼 이름에 로트가 없으면 ② 판독 화면에서 검사표의 로트를 적어 주면 짝이 맞습니다. 다른 기간의 로트일 수도 있습니다.'),
        table(['파일', '이름에서 읽은 것', ''], r.extra.map(function (x) {
          var p = x.parsed;
          return [x.file.name, p.ok ? '품번 ' + (p.part || '-') + ' · 로트 ' + (p.lot || '-') + ' · ' + (p.date || '-') : h('span', { class: 'st fail' }, '이름 규칙과 다름'),
            x.file.hasPdf !== false ? h('a', { class: 'btn btn-sm', href: '#/read', onclick: function () { ui.cur = x.file.id; ui.page = 1; } }, '판독') : ''];
        }))) : null,
      r.badNames.length ? h('section', { class: 'card' }, h('h2', null, '이름 규칙과 다른 파일 ' + r.badNames.length + '개'),
        table(['파일', '짝지은 로트'], r.badNames.map(function (b) { return [b.file.name, b.matched || '(못 찾음)']; }))) : null
    ];
  }

  /* ── ② 판독 ─────────────────────────────── */
  function fileStatus(r) {
    var map = {};
    r.rows.forEach(function (x) { x.files.forEach(function (f) { map[f.file.id] = { row: x, main: x.file && x.file.id === f.file.id }; }); });
    return function (f) {
      var m = map[f.id], rd = db.readings[f.id];
      var done = L.isDone(rd);
      var part = (rd && rd.part) || (m && m.row.plan.part) || L.parseFileName(f.name, settings().nameRule).part;
      var verdict = done ? L.judgeLot(L.specsFor(db.specs, part), rd.values, db.settings).verdict : 'wait';
      return { row: m ? m.row : null, extra: !m, dupOf: m && !m.main, part: part, verdict: verdict, done: done };
    };
  }
  function pageRead() {
    var head0 = pageHead('②', '판독 — 검사표 보며 값 옮기기');
    var withPdf = db.files.filter(function (f) { return f.hasPdf !== false; });
    if (!withPdf.length) return [head0, emptyNotice(db.files.length ? '넣은 것이 파일 이름뿐이라 열어 볼 PDF 가 없습니다.' : '아직 넣은 검사표 PDF 가 없습니다.')];
    var r = rec(), fs = fileStatus(r);
    var list = withPdf.filter(function (f) {
      var s = fs(f);
      if (ui.fileFilter === 'todo') return !s.done || s.verdict === 'hold';
      if (ui.fileFilter === 'fail') return s.done && s.verdict === 'fail';
      return true;
    });
    // 판독 대기를 앞에, 보류(빈 칸 · 못 읽음)를 뒤에
    list = list.map(function (x, i) { return [x, fs(x).done ? 1 : 0, i]; }).sort(function (a, b) { return a[1] - b[1] || a[2] - b[2]; }).map(function (x) { return x[0]; });
    if (!ui.cur || !fileById(ui.cur)) ui.cur = (list[0] || withPdf[0]).id;
    var f = fileById(ui.cur), s = fs(f);
    var idx = list.indexOf(f);
    function go(d) { var arr = list.length ? list : withPdf, i = arr.indexOf(f); var n = arr[(i + d + arr.length) % arr.length]; ui.cur = n.id; ui.page = 1; ui.aiParsed = null; ui.aiText = ''; ui.lowConf = []; render(); }
    var fileSel = h('select', { 'aria-label': '검사표 파일' }, (idx < 0 ? [f].concat(list) : list).map(function (x) {
      var t = fs(x);
      return h('option', { value: x.id, selected: x.id === f.id }, (t.done ? '[' + L.VERDICT_LABEL[t.verdict] + '] ' : '[판독 대기] ') + x.name);
    }));
    fileSel.addEventListener('change', function () { ui.cur = fileSel.value; ui.page = 1; ui.aiParsed = null; ui.aiText = ''; ui.lowConf = []; render(); });
    var filt = h('div', { class: 'tabs', role: 'group', 'aria-label': '파일 거르기', style: 'margin:0' }, [['todo', '판독 대기 · 보류'], ['fail', '불합격'], ['all', '전체 ' + withPdf.length]].map(function (x) {
      return h('button', { type: 'button', 'aria-pressed': ui.fileFilter === x[0] ? 'true' : 'false', onclick: function () { ui.fileFilter = x[0]; ui.cur = ''; render(); } }, x[1]);
    }));
    return [
      pageHead('②', '판독 — 검사표 보며 값 옮기기', '왼쪽 검사표를 보며 오른쪽 칸에 값을 적으면 바로 합불이 나옵니다. 손글씨는 이 도구가 직접 읽지 못하므로, 사람이 옮기거나 AI 에 그림을 보내 읽힌 뒤(반자동) 사람이 확인합니다.'),
      h('div', { class: 'read-bar' }, filt),
      h('div', { class: 'read-bar' },
        h('button', { type: 'button', class: 'btn', onclick: function () { go(-1); } }, '이전'),
        fileSel,
        h('button', { type: 'button', class: 'btn', onclick: function () { go(1); } }, '다음'),
        list.length ? h('span', { class: 'note' }, (idx >= 0 ? (idx + 1) + ' / ' : '') + list.length + '개') : h('span', { class: 'note' }, '거른 목록이 비었습니다')),
      h('div', { class: 'read-grid' }, viewerCard(f), readForm(f, s))
    ];
  }
  function viewerCard(f) {
    var box = h('div', { class: 'viewer' + (ui.zoom === 'big' ? ' big' : '') }, h('div', { class: 'viewer-msg' }, '검사표를 그리는 중…'));
    var pagesNote = h('span', { class: 'note' });
    // 그릴 폭(픽셀) — 화면에 보일 폭 × 화면 배율. 넓은 화면에서는 오른쪽 입력 칸(380px)을 뺍니다
    var avail = Math.max(300, (main.clientWidth || 900) - 70 - (window.innerWidth > 1100 ? 396 : 0));
    var w = Math.round((ui.zoom === 'big' ? 1400 : avail) * Math.min(window.devicePixelRatio || 1, 2));
    pageCanvas(f, ui.page, w).then(function (c) {
      box.innerHTML = '';
      var pw = h('div', { class: 'page-wrap', style: ui.zoom === 'big' ? 'width:1400px' : '' });
      pw.appendChild(c);
      pw.appendChild(maskLayer());
      box.appendChild(pw);
      var np = +c.dataset.pages || 1;
      pagesNote.textContent = np > 1 ? '쪽 ' + ui.page + ' / ' + np : '1쪽';
      if (np > 1) pagesNote.appendChild(h('span', null, ' ', h('button', { type: 'button', class: 'btn btn-sm', disabled: ui.page <= 1, onclick: function () { ui.page--; render(); } }, '이전 쪽'), ' ',
        h('button', { type: 'button', class: 'btn btn-sm', disabled: ui.page >= np, onclick: function () { ui.page++; render(); } }, '다음 쪽')));
    }, function (e) {
      box.innerHTML = '';
      box.appendChild(h('div', { class: 'viewer-msg' }, e.message === 'nobytes'
        ? '이 브라우저에 PDF 내용이 없습니다(백업을 다른 PC 에서 불러왔거나 브라우저 저장소가 막힘). 자료 넣기에서 같은 PDF 를 다시 넣어 주세요.'
        : 'PDF 를 열지 못했습니다: ' + e.message));
    });
    return h('section', { class: 'card', style: 'padding:14px' },
      h('div', { class: 'btn-row', style: 'margin-bottom:10px;align-items:center' },
        h('strong', { style: 'margin-right:auto;overflow-wrap:anywhere' }, f.name),
        pagesNote,
        h('button', { type: 'button', class: 'btn btn-sm', 'aria-pressed': ui.zoom === 'big' ? 'true' : 'false', onclick: function () { ui.zoom = ui.zoom === 'big' ? 'fit' : 'big'; render(); } }, ui.zoom === 'big' ? '폭 맞춤' : '크게 보기'),
        h('button', { type: 'button', class: 'btn btn-sm', 'aria-pressed': ui.drawMask ? 'true' : 'false', onclick: function () { ui.drawMask = !ui.drawMask; render(); } }, ui.drawMask ? '가릴 영역 그리기 끝' : '가릴 영역 그리기')),
      ui.drawMask ? h('p', { class: 'alert info' }, '검사표 위를 끌어 네모를 그리면, AI 에 보낼 그림에서 그 자리를 흰색으로 덮습니다(검사자 이름 · 서명 칸 등). 모든 검사표에 같은 자리로 적용됩니다.') : null,
      box,
      db.masks.length ? h('p', { class: 'note', style: 'margin:8px 0 0' }, 'AI 에 보낼 때 가리는 영역 ' + db.masks.length + '곳 (빨간 점선) ',
        h('button', { type: 'button', class: 'btn btn-sm', onclick: function () { db.masks = []; save(); render(); } }, '모두 지우기')) : null);
  }
  function maskLayer() {
    var layer = h('div', { class: 'mask-layer' + (ui.drawMask ? ' drawing' : '') });
    (db.masks || []).forEach(function (m, i) {
      layer.appendChild(h('div', { class: 'mask', style: 'left:' + m.x * 100 + '%;top:' + m.y * 100 + '%;width:' + m.w * 100 + '%;height:' + m.h * 100 + '%', title: 'AI 에 보낼 때 가림' }, h('span', null, (m.label || '가릴 영역 ' + (i + 1)))));
    });
    if (!ui.drawMask) return layer;
    var start = null, tmp = null;
    function rel(e) { var b = layer.getBoundingClientRect(); return { x: Math.max(0, Math.min(1, (e.clientX - b.left) / b.width)), y: Math.max(0, Math.min(1, (e.clientY - b.top) / b.height)) }; }
    layer.addEventListener('pointerdown', function (e) { e.preventDefault(); start = rel(e); tmp = h('div', { class: 'mask' }); layer.appendChild(tmp); layer.setPointerCapture(e.pointerId); });
    layer.addEventListener('pointermove', function (e) {
      if (!start) return; var p = rel(e);
      tmp.style.left = Math.min(start.x, p.x) * 100 + '%'; tmp.style.top = Math.min(start.y, p.y) * 100 + '%';
      tmp.style.width = Math.abs(p.x - start.x) * 100 + '%'; tmp.style.height = Math.abs(p.y - start.y) * 100 + '%';
    });
    layer.addEventListener('pointerup', function (e) {
      if (!start) return; var p = rel(e);
      var m = { x: L.round(Math.min(start.x, p.x), 4), y: L.round(Math.min(start.y, p.y), 4), w: L.round(Math.abs(p.x - start.x), 4), h: L.round(Math.abs(p.y - start.y), 4) };
      start = null;
      if (m.w > 0.01 && m.h > 0.005) { db.masks.push(m); save(); toast('가릴 영역을 더했습니다.'); }
      render();
    });
    return layer;
  }
  function readForm(f, s) {
    var rd = db.readings[f.id] || {};
    var row = s.row;
    var parts = [];
    db.specs.forEach(function (x) { if (parts.indexOf(x.part) < 0) parts.push(x.part); });
    var part = s.part || '';
    var partSel = h('select', { 'aria-label': '품번' }, [h('option', { value: '' }, '(품번 고르기)')].concat(parts.map(function (p) { return h('option', { value: p, selected: L.key(p) === L.key(part) }, p); })));
    if (part && !parts.some(function (p) { return L.key(p) === L.key(part); })) partSel.appendChild(h('option', { value: part, selected: true }, part + ' (기준표에 없음)'));
    partSel.addEventListener('change', function () { keep(); var r0 = db.readings[f.id] || (db.readings[f.id] = { values: {}, done: false }); r0.part = partSel.value; save(); render(); });
    var pn = L.parseFileName(f.name, settings().nameRule);
    var lotIn = h('input', { value: rd.lot || (row ? row.plan.lot : '') || pn.lot, 'aria-label': '로트', spellcheck: 'false' });
    var dateIn = h('input', { value: rd.date || (row ? row.plan.date : '') || pn.date, placeholder: 'YYYY-MM-DD', 'aria-label': '검사일' });
    var specs = L.specsFor(db.specs, part);
    var vals = Object.assign({}, rd.values || {});
    if (ui.aiParsed && ui.aiParsed.fid === f.id) Object.keys(ui.aiParsed.values).forEach(function (k) { vals[k] = ui.aiParsed.values[k]; });
    var verdictBox = h('div', { class: 'verdict' });
    var inputs = {};
    function judgeAll() {
      var cur = {};
      specs.forEach(function (sp) { cur[sp.item] = inputs[sp.item].input.value; });
      var j = L.judgeLot(specs, cur, db.settings);
      j.items.forEach(function (it) {
        var o = inputs[it.item];
        o.row.className = 'item-row ' + (it.status === 'pass' ? 'pass' : it.status === 'fail' ? 'fail' : it.status === 'unread' ? 'hold' : '') + ((ui.lowConf || []).indexOf(it.item) >= 0 ? ' low' : '');
        o.jd.textContent = it.status === 'pass' ? '합격' + (it.near ? ' · 경계 근처' : '') : it.status === 'fail' ? '불합격 — ' + it.msg : it.status === 'blank' ? '빈 칸' : '확인 필요 — ' + it.msg;
      });
      verdictBox.innerHTML = '';
      add(verdictBox, ['이 검사표 판정: ', st(j.verdict), j.fails.length ? h('span', { class: 'note' }, '벗어난 항목: ' + j.fails.map(function (x) { return x.item; }).join(', ')) : null,
        j.blanks.length && j.verdict !== 'fail' ? h('span', { class: 'note' }, '빈 칸 ' + j.blanks.length + '개') : null]);
      return { values: cur, judge: j };
    }
    function keep(done) {
      var cur = {};
      specs.forEach(function (sp) { cur[sp.item] = inputs[sp.item].input.value.trim(); });
      var r0 = db.readings[f.id] || {};
      db.readings[f.id] = { values: Object.assign({}, r0.values || {}, cur), part: partSel.value, lot: lotIn.value.trim(), date: L.toDate(dateIn.value) || dateIn.value.trim(), by: ui.aiParsed && ui.aiParsed.fid === f.id ? 'AI 읽기 + 사람 확인' : (r0.by || '사람'), at: nowText(), done: done === undefined ? (r0.values ? r0.done !== false : false) : done };
      if (db.readings[f.id].done === false && !Object.keys(cur).some(function (k) { return cur[k]; }) && !r0.values) delete db.readings[f.id];
      save();
    }
    var rows = specs.map(function (sp) {
      var input = h('input', { value: vals[sp.item] == null ? '' : vals[sp.item], inputmode: sp.kind === 'okng' ? 'text' : 'decimal', 'aria-label': sp.item + ' 측정값', autocomplete: 'off', spellcheck: 'false' });
      var jd = h('div', { class: 'jd' });
      var row0 = h('div', { class: 'item-row' }, h('span', { class: 'nm' }, sp.item), input, h('span', { class: 'sp' }, '기준 ' + L.specText(sp)), jd);
      inputs[sp.item] = { input: input, jd: jd, row: row0 };
      input.addEventListener('input', judgeAll);
      input.addEventListener('change', function () { keep(); });
      input.addEventListener('keydown', function (e) {
        if (e.key !== 'Enter') return;
        e.preventDefault();
        var ks = Object.keys(inputs), i = ks.indexOf(sp.item);
        if (i < ks.length - 1) inputs[ks[i + 1]].input.focus(); else saveDone(true);
      });
      return row0;
    });
    function saveDone(next) {
      keep(true);
      var j = judgeAll().judge;
      toast('저장했습니다 — ' + L.VERDICT_LABEL[j.verdict] + '.');
      ui.aiParsed = null; ui.aiText = ''; ui.lowConf = [];
      if (next) {
        var r = rec(), fsx = fileStatus(r);
        var todo = db.files.filter(function (x) { return x.hasPdf !== false && x.id !== f.id && !fsx(x).done; });
        if (todo.length) { ui.cur = todo[0].id; ui.page = 1; }
      }
      render();
    }
    var form = h('section', { class: 'card read-form' },
      h('h2', null, '값 옮기기'),
      s.extra ? h('p', { class: 'alert warn' }, '예정 목록과 짝이 없는 파일입니다. 검사표에 적힌 로트를 아래에 적으면 짝을 찾습니다.') : null,
      s.dupOf ? h('p', { class: 'alert info' }, '같은 로트의 파일이 더 있습니다(중복 업로드). 두 파일 판정이 다르면 ① 화면에 알림이 뜹니다.') : null,
      h('div', { class: 'meta-grid' }, fld('품번', partSel), fld('로트', lotIn), fld('검사일', dateIn)),
      row && !s.extra ? h('p', { class: 'note', style: 'margin:6px 0 0' }, '예정 목록: ' + [row.plan.date, row.plan.part, row.plan.name, row.plan.lot].filter(Boolean).join(' · ')) : null,
      !part ? h('p', { class: 'alert warn' }, '품번을 골라 주세요. 고른 품번의 검사 항목이 나옵니다.') : !specs.length ? h('p', { class: 'alert warn' }, '스펙 기준표에 품번 ' + part + ' 의 항목이 없습니다. ⑤ 스펙 기준표에서 넣어 주세요.') : null,
      h('div', { class: 'item-rows' }, rows),
      specs.length ? verdictBox : null,
      specs.length ? h('p', { class: 'note', style: 'margin:8px 0' }, '빈 칸은 「빈 칸」(검사 항목 누락), 알아볼 수 없으면 「?」 를 적어 주세요(보류). 외관은 OK / NG. Enter 로 다음 칸.') : null,
      h('div', { class: 'btn-row' },
        h('button', { type: 'button', class: 'btn btn-primary', disabled: !specs.length, onclick: function () { saveDone(true); } }, '판독 완료 · 다음'),
        h('button', { type: 'button', class: 'btn', disabled: !specs.length, onclick: function () { saveDone(false); } }, '판독 완료'),
        L.isDone(rd) ? h('button', { type: 'button', class: 'btn btn-sm', onclick: function () { db.readings[f.id].done = false; save(); render(); toast('다시 「판독 대기」로 돌렸습니다.'); } }, '다시 대기로') : null),
      L.isDone(rd) ? h('p', { class: 'note', style: 'margin:8px 0 0' }, '판독: ' + (rd.by || '') + ' · ' + (rd.at || '')) : null,
      specs.length ? aiReadPanel(f, specs) : null);
    lotIn.addEventListener('change', function () { keep(); });
    dateIn.addEventListener('change', function () { keep(); });
    if (specs.length) setTimeout(judgeAll, 0);
    return form;
  }
  function aiReadPanel(f, specs) {
    var prompt = L.buildReadPrompt(specs);
    var ans = h('textarea', { rows: 6, placeholder: 'AI 의 답(JSON)을 여기에 붙여 넣어 주세요.', 'aria-label': 'AI 답' });
    ans.value = ui.aiText || '';
    function apply() {
      var p = L.parseAiReading(ans.value, specs);
      ui.aiText = ans.value;
      if (!p.ok) { toast(p.error, true); return; }
      ui.aiParsed = { fid: f.id, values: p.values }; ui.lowConf = p.lowConf;
      var r0 = db.readings[f.id] || (db.readings[f.id] = { values: {}, done: false });
      if (p.lot && !r0.lot) r0.lot = p.lot;
      if (p.date && !r0.date) r0.date = p.date;
      save(); render();
      toast('AI 가 읽은 값을 칸에 넣었습니다. 노란 칸(확신 낮음)을 검사표와 대조한 뒤 「판독 완료」를 눌러 주세요.' + (p.missing.length ? ' 빠진 항목: ' + p.missing.join(', ') : ''));
    }
    function saveImage() {
      maskedImage(f, ui.page).then(function (c) {
        c.toBlob(function (b) { download(f.name.replace(/\.pdf$/i, '') + '_가림.jpg', b); toast('그림을 받았습니다(가릴 영역은 흰색). AI 대화창에 이 그림을 첨부해 주세요.'); }, 'image/jpeg', 0.88);
      }, function (e) { toast('그림을 만들지 못했습니다: ' + e.message, true); });
    }
    function copyImage() {
      if (!(navigator.clipboard && window.ClipboardItem && window.isSecureContext)) { toast('이 브라우저에서는 그림 복사가 안 됩니다. 「그림 받기」를 써 주세요.', true); return; }
      maskedImage(f, ui.page).then(function (c) {
        c.toBlob(function (b) { navigator.clipboard.write([new window.ClipboardItem({ 'image/png': b })]).then(function () { toast('그림을 복사했습니다. AI 대화창에 붙여 넣어 주세요.'); }, function () { toast('그림을 복사하지 못했습니다. 「그림 받기」를 써 주세요.', true); }); }, 'image/png');
      });
    }
    var cfg = E.load(), ready = E.isReady(cfg);
    var sendBtn = h('button', { type: 'button', class: 'btn', disabled: !ready, title: ready ? E.describe(cfg) : 'AI 연결 설정이 필요합니다' }, '그림과 함께 AI 서버로 보내기(선택)');
    sendBtn.addEventListener('click', function () {
      var c = E.load(), v = E.validateConfig(c, location.protocol);
      if (v.errors.length) { toast(v.errors[0], true); return; }
      sendBtn.disabled = true; sendBtn.textContent = '보내는 중…';
      maskedImage(f, ui.page).then(function (cv) {
        var msgs = [{ role: 'system', content: '너는 손으로 쓴 제품 검사표의 값을 옮겨 적는 보조야. 그림에 없는 값을 만들지 마.' },
          { role: 'user', content: [{ type: 'text', text: prompt }, { type: 'image_url', image_url: { url: cv.toDataURL('image/jpeg', 0.88) } }] }];
        return E.callChat(c, msgs, { maxTokens: 1500 });
      }).then(function (text) { ans.value = text; ui.aiText = text; apply(); }, function (e) { toast(e.message, true); sendBtn.disabled = false; sendBtn.textContent = '그림과 함께 AI 서버로 보내기(선택)'; });
    });
    var demo = f.sample && SM.truth[f.name] ? h('button', { type: 'button', class: 'btn btn-sm', onclick: function () {
      var t = SM.truth[f.name], v = {}, low = [];
      specs.forEach(function (sp, i) { v[sp.item] = t[sp.item] == null ? '' : t[sp.item]; if (i === 1) low.push(sp.item); });
      var plan = SM.plan.filter(function (p) { return f.name.indexOf(p.lot) >= 0; })[0];
      ans.value = '```json\n' + JSON.stringify({ 로트: plan ? plan.lot : (/^스캔_/.test(f.name) ? SM.planDetail.scanned : ''), 검사일: plan ? plan.date : '2026-10-15', 값: v, 확신낮음: low }, null, 2) + '\n```';
      ui.aiText = ans.value; toast('가상 「AI 답」 예시를 넣었습니다(샘플 전용). 「답 읽어 칸 채우기」를 눌러 보세요.');
    } }, '가상 AI 답 예시 넣기(샘플 전용)') : null;
    return h('details', { class: 'block', style: 'margin-top:14px', open: !!ui.aiText },
      h('summary', null, 'AI 로 읽기 (반자동)'),
      h('ol', { class: 'steps' },
        h('li', null, '검사표 그림을 받거나 복사합니다. 가릴 영역(검사자 서명 등)은 흰색으로 덮입니다.'),
        h('li', null, '회사가 허용한 AI 대화창에 그림을 첨부하고 아래 프롬프트를 붙여 넣습니다.'),
        h('li', null, 'AI 의 답(JSON)을 붙여 넣고 「답 읽어 칸 채우기」 → 검사표와 대조해 고친 뒤 「판독 완료」.')),
      h('div', { class: 'btn-row' },
        h('button', { type: 'button', class: 'btn', onclick: saveImage }, '그림 받기(JPG)'),
        h('button', { type: 'button', class: 'btn', onclick: copyImage }, '그림 복사'),
        h('button', { type: 'button', class: 'btn btn-primary', onclick: function () { copyText(prompt); } }, '프롬프트 복사')),
      h('details', { style: 'margin:8px 0' }, h('summary', null, '프롬프트 보기'), h('pre', { class: 'mono', style: 'white-space:pre-wrap;background:#fafbfd;border:1px solid var(--line);border-radius:10px;padding:10px' }, prompt)),
      ans,
      h('div', { class: 'btn-row', style: 'margin-top:8px' },
        h('button', { type: 'button', class: 'btn btn-primary', onclick: apply }, '답 읽어 칸 채우기'),
        h('span', { class: 'ai-send' }, sendBtn, ready ? null : h('small', { class: 'note', style: 'margin-left:6px' }, '자동 보내기는 ', h('a', { href: '#/settings' }, 'AI 연결 설정'), ' 후에(그림 입력을 받는 모델이어야 합니다).')),
        demo),
      h('p', { class: 'note', style: 'margin:8px 0 0' }, '외부 AI 에 검사표 그림을 보내도 되는지는 회사 보안 기준을 먼저 확인해 주세요(기획서 10장). AI 가 읽은 값은 그대로 믿지 말고 반드시 검사표와 대조합니다.'));
  }

  /* ── ③ 합불 결과 ─────────────────────────── */
  function pageResult() {
    var head0 = pageHead('③', '합불 결과 — 불합격 · 검사 누락 · 월별 불량률');
    if (!db.plan.length && !db.files.length) return [head0, emptyNotice()];
    var r = rec(), c = r.counts, fl = L.failList(r), ml = L.missingList(r), mon = L.monthly(r), parts = L.byPart(r), items = L.byItem(r);
    var judged = c.pass + c.fail;
    var maxPlan = Math.max.apply(null, mon.map(function (m) { return m.plan; }).concat([1]));
    function seg(cls, n, total) { return n ? h('i', { class: cls, style: 'width:' + (n / total * 100) + '%', title: L.VERDICT_LABEL[cls] + ' ' + n }) : null; }
    return [
      pageHead('③', '합불 결과 — 불합격 · 검사 누락 · 월별 불량률', '판독한 값과 스펙 기준표로 판정한 결과입니다. 불합격률 = 불합격 ÷ 판정된 로트(합격 + 불합격).',
        h('div', { class: 'btn-row' }, h('button', { type: 'button', class: 'btn btn-primary', onclick: function () { exportResult(r); } }, '엑셀로 내려받기'))),
      h('div', { class: 'tiles' },
        tile('불합격', c.fail + '로트', '판정 ' + judged + '로트 중 ' + pct(judged ? c.fail / judged : null), c.fail ? 'over' : 'ok'),
        tile('검사 누락', (c.missing + c.wait) + '로트', '업로드 누락 ' + c.missing + ' · 판독 대기 ' + c.wait, c.missing ? 'over' : null),
        tile('보류', c.hold + '로트', '빈 칸 · 못 읽은 칸 · 확인 필요'),
        tile('합격', c.pass + '로트', '경계 근처 항목은 항목별 표에')),
      h('section', { class: 'card' }, h('h2', null, '불합격 제품 리스트 (' + c.fail + '로트 · ' + fl.length + '항목)'),
        fl.length ? table(['예정일', '품번', '품명', '로트', '수량', '벗어난 항목', '기준', '적힌 값', '내용', '파일'], fl.map(function (x) {
          return [x.date, x.part, x.name || '', x.lot, x.qty == null ? '' : x.qty, x.item, x.spec, x.raw, x.msg, x.file];
        }), { num: [0, 0, 0, 0, 1, 0, 0, 1, 0, 0], nw: [0, 1, 3, 6] }) : h('p', { class: 'note' }, '판정된 로트 가운데 불합격이 없습니다.')),
      h('section', { class: 'card' }, h('h2', null, '검사 누락 리스트 (' + ml.length + '건)'),
        h('p', { class: 'note' }, '업로드 누락 = 공유폴더에 검사표가 없음 · 판독 대기 = 검사표는 있으나 아직 옮기지 않음 · 검사 항목 누락 = 검사표에 빈 칸 · 판독 확인 필요 = 글씨를 못 읽었거나 단위가 다름.'),
        ml.length ? table(['예정일', '품번', '로트', '구분', '내용', '파일'], ml.map(function (x) {
          return { cls: x.type === '업로드 누락' ? 'row-missing' : null, cells: [x.date, x.part, x.lot, st(x.type === '업로드 누락' ? 'missing' : x.type === '판독 대기' ? 'wait' : 'hold', x.type), x.detail, x.file] };
        }), { nw: [0, 1, 2] }) : h('p', { class: 'note' }, '빠진 것이 없습니다.')),
      h('section', { class: 'card' }, h('h2', null, '월별 요약'),
        h('div', { class: 'legend', style: 'margin-bottom:8px' }, [['pass', '합격'], ['fail', '불합격'], ['hold', '보류'], ['wait', '판독 대기'], ['missing', '업로드 누락']].map(function (x) { return h('span', { class: 'lg' }, h('i', { class: x[0] }), x[1]); })),
        h('div', { class: 'mon-bars', style: 'margin-bottom:14px' }, mon.map(function (m) {
          return h('div', { class: 'mon-bar' }, h('span', null, m.label),
            h('div', { class: 'bar', style: 'width:' + (m.plan / maxPlan * 100) + '%' }, seg('pass', m.pass, m.plan), seg('fail', m.fail, m.plan), seg('hold', m.hold + m.nospec, m.plan), seg('wait', m.wait, m.plan), seg('missing', m.missing, m.plan)),
            h('span', { class: 'num note' }, '불합격률 ' + pct(m.failRate)));
        })),
        table(['월', '예정', '업로드', '업로드율', '판정', '합격', '불합격', '불합격률', '보류', '판독 대기', '업로드 누락', '불합격 수량'], mon.map(function (m) {
          return [m.label, m.plan, m.uploaded, pct(m.uploadRate), m.judged, m.pass, m.fail, pct(m.failRate), m.hold + m.nospec, m.wait, m.missing, m.failQty || ''];
        }), { num: [0, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 1] })),
      h('div', { class: 'grid-2' },
        h('section', { class: 'card' }, h('h2', null, '품번별'),
          table(['품번', '품명', '예정', '판정', '불합격', '불합격률', '업로드 누락'], parts.map(function (p) { return [p.part, p.name || '', p.plan, p.judged, p.fail, pct(p.failRate), p.missing]; }), { num: [0, 0, 1, 1, 1, 1, 1] })),
        h('section', { class: 'card' }, h('h2', null, '항목별 (불합격 · 경계 근처 많은 순)'),
          items.length ? table(['품번', '항목', '기준', '판정', '불합격', '하한 밑', '상한 위', '경계 근처', '빈 칸'], items.map(function (x) { return [x.part, x.item, x.spec, x.n, x.fail, x.low, x.high, x.near, x.blank]; }), { num: [0, 0, 0, 1, 1, 1, 1, 1, 1] }) : h('p', { class: 'note' }, '판독한 값이 없습니다.'),
          h('p', { class: 'note', style: 'margin-top:8px' }, '경계 근처 = 합격이지만 공차 폭의 ' + settings().nearPct + '% 안쪽(설정에서 바꿈). 불합격이 나기 전에 쏠림을 보는 참고값입니다.')))
    ];
  }
  function exportResult(r) {
    var wb = XLSX.utils.book_new();
    function sheet(name, head, rows) { XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([head].concat(rows)), name); }
    sheet('합불_전체', ['예정일', '품번', '품명', '로트', '수량', '상태', '벗어난 항목', '파일', '알림'], r.rows.map(function (x) {
      return [x.plan.date, x.plan.part, x.plan.name || '', x.plan.lot, x.plan.qty, L.VERDICT_LABEL[x.status], x.judge ? x.judge.fails.map(function (i) { return i.item; }).join(', ') : '', x.files.map(function (f) { return f.file.name; }).join(' / '), x.notes.join(' · ')];
    }));
    sheet('불합격_리스트', ['예정일', '품번', '품명', '로트', '수량', '벗어난 항목', '기준', '적힌 값', '읽은 값', '내용', '파일'], L.failList(r).map(function (x) { return [x.date, x.part, x.name || '', x.lot, x.qty, x.item, x.spec, x.raw, x.value, x.msg, x.file]; }));
    sheet('검사누락_리스트', ['예정일', '품번', '품명', '로트', '구분', '내용', '파일'], L.missingList(r).map(function (x) { return [x.date, x.part, x.name || '', x.lot, x.type, x.detail, x.file]; }));
    sheet('월별_요약', ['월', '예정', '업로드', '업로드율', '판정', '합격', '불합격', '불합격률', '보류', '판독 대기', '업로드 누락', '불합격 수량'], L.monthly(r).map(function (m) {
      return [m.label, m.plan, m.uploaded, m.uploadRate == null ? '' : L.round(m.uploadRate, 4), m.judged, m.pass, m.fail, m.failRate == null ? '' : L.round(m.failRate, 4), m.hold + m.nospec, m.wait, m.missing, m.failQty];
    }));
    sheet('품번별', ['품번', '품명', '예정', '판정', '불합격', '불합격률', '업로드 누락'], L.byPart(r).map(function (p) { return [p.part, p.name || '', p.plan, p.judged, p.fail, p.failRate == null ? '' : L.round(p.failRate, 4), p.missing]; }));
    sheet('항목별', ['품번', '항목', '기준', '판정', '불합격', '하한 밑', '상한 위', '경계 근처', '빈 칸'], L.byItem(r).map(function (x) { return [x.part, x.item, x.spec, x.n, x.fail, x.low, x.high, x.near, x.blank]; }));
    var long = [];
    r.rows.forEach(function (x) { if (x.judge) x.judge.items.forEach(function (it) { long.push([x.plan.date, x.plan.part, x.plan.lot, it.item, it.spec, it.raw, it.value == null ? '' : it.value, L.VERDICT_LABEL[it.status] || ({ blank: '빈 칸', unread: '확인 필요' })[it.status], it.msg, x.reading && x.reading.by || '', x.file ? x.file.name : '']); }); });
    sheet('판독값', ['예정일', '품번', '로트', '항목', '기준', '적힌 값', '읽은 값', '판정', '내용', '판독', '파일'], long);
    sheet('예정에_없는_파일', ['파일', '이름 규칙'], r.extra.map(function (x) { return [x.file.name, x.parsed.ok ? '맞음' : '다름']; }));
    XLSX.writeFile(wb, '합불판정_' + stamp() + '.xlsx');
  }

  /* ── ④ AI 요약 ───────────────────────────── */
  function pageAi() {
    var head0 = pageHead('④', 'AI 요약 프롬프트');
    if (!db.plan.length) return [head0, emptyNotice()];
    var s = settings(), r = rec();
    var built = L.buildSummaryPrompt(r, { mask: s.maskAlias });
    var mask = h('input', { type: 'checkbox' }); mask.checked = s.maskAlias;
    mask.addEventListener('change', function () { db.settings.maskAlias = mask.checked; save(); render(); });
    var answer = h('textarea', { rows: 10, 'aria-label': 'AI 답' }); answer.value = db.aiNote || '';
    answer.addEventListener('change', function () { db.aiNote = L.unmask(answer.value, built.map); save(); });
    var mapRows = Object.keys(built.map).map(function (k) { return [built.map[k], k]; });
    return [
      pageHead('④', 'AI 요약 프롬프트', '계산된 숫자만 담은 프롬프트입니다. 회사가 허용한 AI 에 붙여 넣어 보고용 요약과 확인할 점을 받습니다.'),
      h('section', { class: 'card' },
        h('label', { class: 'opt' }, mask, h('span', null, h('span', { class: 't' }, '품번을 「제품1」 같은 별칭으로 가리기(권장)'), h('span', { class: 's' }, '대응표는 이 PC 에만 있고, 답의 별칭은 원래 품번으로 되돌려 저장합니다.'))),
        mapRows.length && s.maskAlias ? h('details', { style: 'margin-top:8px' }, h('summary', null, '별칭 대응표 ' + mapRows.length + '개'), table(['별칭', '품번'], mapRows)) : null,
        h('pre', { class: 'mono', style: 'white-space:pre-wrap;background:#fafbfd;border:1px solid var(--line);border-radius:10px;padding:12px;margin-top:12px;max-height:420px;overflow:auto' }, built.text),
        h('div', { class: 'btn-row', style: 'margin:10px 0' },
          h('button', { type: 'button', class: 'btn btn-primary', onclick: function () { copyText(built.text); } }, '프롬프트 복사'),
          AIP.sendButton('설정한 AI 서버로 보내기(선택)', function () { return built.text; }, function (text) { text = L.unmask(text, built.map); answer.value = text; db.aiNote = text; save(); toast('AI 답을 받았습니다(별칭은 원래 품번으로 되돌림).'); },
            { toast: toast, settingsHref: '#/settings', system: '너는 제조 품질 담당자를 돕는 보조야. 주어진 사실 밖의 숫자를 만들지 마.' })),
        fld('AI 답 (붙여 넣으면 이 브라우저에 저장)', answer))
    ];
  }

  /* ── ⑤ 스펙 기준표 ───────────────────────── */
  function pageSpec() {
    var rows = db.specs;
    function upd(i, k, v) {
      var s0 = Object.assign({}, rows[i]); s0[k] = v;
      var c = L.cleanSpec({ part: s0.part, item: s0.item, lower: s0.lower, upper: s0.upper, unit: s0.unit, kind: s0.kind === 'okng' ? 'OK/NG' : '수치' });
      if (c.error && !/바꿔 넣/.test(c.error)) toast(c.error, true);
      delete c.error; rows[i] = c; save(); render();
    }
    var t = h('table', { class: 'list spec' });
    t.appendChild(h('thead', null, h('tr', null, ['품번', '검사 항목', '하한', '상한', '단위', '판정 방식', ''].map(function (x) { return h('th', null, x); }))));
    var tb = h('tbody');
    rows.forEach(function (s0, i) {
      function inp(k, num) { var e = h('input', { value: s0[k] == null ? '' : s0[k], inputmode: num ? 'decimal' : null, 'aria-label': k }); e.addEventListener('change', function () { upd(i, k, e.value); }); return e; }
      var kind = h('select', { 'aria-label': '판정 방식' }, [['num', '수치'], ['okng', 'OK/NG']].map(function (o) { return h('option', { value: o[0], selected: s0.kind === o[0] }, o[1]); }));
      kind.addEventListener('change', function () { upd(i, 'kind', kind.value); });
      tb.appendChild(h('tr', null, h('td', null, inp('part')), h('td', null, inp('item')), h('td', null, s0.kind === 'okng' ? '-' : inp('lower', true)), h('td', null, s0.kind === 'okng' ? '-' : inp('upper', true)), h('td', null, inp('unit')), h('td', null, kind),
        h('td', null, h('button', { type: 'button', class: 'btn btn-sm', onclick: function () { rows.splice(i, 1); save(); render(); } }, '빼기'))));
    });
    t.appendChild(tb);
    return [
      pageHead('⑤', '스펙 기준표', '품번별 검사 항목과 하한 · 상한입니다. 엑셀로 넣은 뒤 여기서 고칠 수 있습니다. 상한만 있는 항목(예: 흔들림 0.03 이하)은 하한을 비워 둡니다.',
        h('div', { class: 'btn-row' },
          h('button', { type: 'button', class: 'btn', onclick: function () { rows.push({ part: rows.length ? rows[rows.length - 1].part : '', item: '새 항목', lower: null, upper: null, unit: 'mm', kind: 'num' }); save(); render(); } }, '줄 더하기'),
          h('button', { type: 'button', class: 'btn', disabled: !rows.length, onclick: function () {
            var wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['품번', '검사 항목', '하한', '상한', '단위', '판정 방식']].concat(rows.map(function (s0) { return [s0.part, s0.item, s0.lower, s0.upper, s0.unit, s0.kind === 'okng' ? 'OK/NG' : '수치']; }))), '스펙기준');
            XLSX.writeFile(wb, '스펙기준표_' + stamp() + '.xlsx');
          } }, '엑셀로 내려받기'))),
      rows.length ? h('section', { class: 'card' }, h('div', { class: 'table-wrap' }, t)) : emptyNotice('스펙 기준표가 비어 있습니다.'),
      h('section', { class: 'card' }, h('h2', null, '판정 규칙 (설정에서 바꿈)'),
        h('ul', null,
          h('li', null, '한 항목이라도 하한 · 상한을 벗어나면 그 로트는 불합격입니다(빈 칸이 함께 있어도).'),
          h('li', null, '하한 · 상한과 같은 값은 ' + (settings().inclusive ? '합격' : '불합격') + '으로 봅니다.'),
          h('li', null, '빈 칸이 있으면 ' + (settings().blankAs === 'hold' ? '보류(검사 항목 누락)' : '적힌 칸만으로 판정') + ', 못 읽은 칸(「?」 · 단위 다름)은 보류입니다.'),
          h('li', null, '단위가 적혀 있으면 길이(mm · cm · μm)와 무게(g · kg)는 기준 단위로 바꿔 비교하고, 종류가 다르면 보류합니다.')))
    ];
  }

  /* ── 설정 ───────────────────────────────── */
  function pageSettings() {
    var s = settings();
    var inc = h('select', { 'aria-label': '경계값' }, [['1', '같으면 합격(포함)'], ['0', '같으면 불합격(미포함)']].map(function (o) { return h('option', { value: o[0], selected: (s.inclusive ? '1' : '0') === o[0] }, o[1]); }));
    var blank = h('select', { 'aria-label': '빈 칸' }, [['hold', '보류 — 검사 누락으로 셈'], ['ignore', '무시 — 적힌 칸만으로 판정']].map(function (o) { return h('option', { value: o[0], selected: s.blankAs === o[0] }, o[1]); }));
    var near = h('input', { type: 'number', min: 0, max: 50, step: 1, value: s.nearPct });
    var backup = h('input', { type: 'file', accept: '.json,application/json' });
    backup.addEventListener('change', function () {
      var f = backup.files[0]; if (!f) return;
      f.text().then(function (t) {
        var o = JSON.parse(t); if (!o || !Array.isArray(o.plan)) throw new Error('이 도구의 백업 파일이 아닙니다.');
        db = L.restoreDb(o); save(); toast('백업을 불러왔습니다. PDF 내용은 백업에 없으니 판독하려면 PDF 를 다시 넣어 주세요.'); render();
      }).catch(function (e) { toast('불러오지 못했습니다: ' + e.message, true); });
    });
    return [
      pageHead('설정', '판정 규칙 · 파일 이름 규칙 · AI 연결 · 백업'),
      h('section', { class: 'card' }, h('h2', null, '판정 규칙'),
        h('div', { class: 'form-grid' }, fld('하한 · 상한과 같은 값', inc), fld('빈 칸이 있을 때', blank, '불합격 항목이 있으면 빈 칸과 관계없이 불합격'), fld('「경계 근처」 — 공차 폭의 몇 % 안', near, '0 이면 표시하지 않음')),
        h('div', { class: 'btn-row', style: 'margin-top:12px' }, h('button', { type: 'button', class: 'btn btn-primary', onclick: function () {
          db.settings = L.cleanSettings(Object.assign({}, db.settings, { inclusive: inc.value === '1', blankAs: blank.value, nearPct: +near.value })); save(); render(); toast('저장했습니다.');
        } }, '저장'))),
      ruleCard(true),
      h('section', { class: 'card' }, h('h2', null, 'AI 에 보낼 그림에서 가리는 영역 (' + db.masks.length + '곳)'),
        h('p', { class: 'note' }, '② 판독 화면의 「가릴 영역 그리기」로 정합니다. 쪽 크기 대비 비율이라 같은 양식이면 모든 검사표에 같은 자리로 적용됩니다.'),
        db.masks.length ? h('div', { class: 'btn-row' }, h('button', { type: 'button', class: 'btn', onclick: function () { db.masks = []; save(); render(); } }, '모두 지우기')) : null),
      AIP.settingsCard({ toast: toast, onChange: render }),
      h('section', { class: 'card' }, h('h2', null, '백업'),
        h('p', { class: 'note' }, '예정 목록 · 기준표 · 파일 목록 · 판독값은 이 브라우저에만 있습니다. 다른 PC 로 옮기거나 브라우저 정리 전에 JSON 으로 받아 두세요. PDF 내용은 백업에 넣지 않습니다(용량).'),
        h('div', { class: 'btn-row' },
          h('button', { type: 'button', class: 'btn', onclick: function () { download('불량제품파악_백업_' + stamp() + '.json', new Blob([JSON.stringify(db)], { type: 'application/json' })); } }, 'JSON 백업 내려받기'),
          h('label', { class: 'btn' }, backup, 'JSON 백업 불러오기'),
          h('button', { type: 'button', class: 'btn btn-danger', onclick: function () { if (confirm('모든 자료(예정 목록 · 기준표 · 파일 · 판독값)를 지울까요?')) { db = L.emptyDb(); db.cleared = true; S.clearPdf(); docCache = {}; canvasCache = {}; save(); render(); toast('모두 지웠습니다.'); } } }, '모든 자료 지우기')))
    ];
  }

  /* ── 라우터 ─────────────────────────────── */
  var PAGES = [
    { id: 'import', no: '0', t: '자료 넣기', s: '예정 목록 · 기준표 · PDF', fn: pageImport },
    { id: 'check', no: '①', t: '업로드 점검', s: '누락 · 중복 · 이름 규칙', fn: pageCheck },
    { id: 'read', no: '②', t: '판독', s: '검사표 보며 값 옮기기 · AI', fn: pageRead },
    { id: 'result', no: '③', t: '합불 결과', s: '불합격 · 검사 누락 · 월별', fn: pageResult },
    { id: 'ai', no: '④', t: 'AI 요약', s: '숫자만 · 품번 가림', fn: pageAi },
    { id: 'spec', no: '⑤', t: '스펙 기준표', s: '항목 · 하한 · 상한', fn: pageSpec },
    { id: 'settings', no: '설', t: '설정', s: '판정 규칙 · AI · 백업', fn: pageSettings }
  ];
  function route() { var id = (location.hash || '').replace(/^#\//, '').split('?')[0]; return PAGES.filter(function (p) { return p.id === id; })[0] || (db.plan.length || db.files.length ? PAGES[1] : PAGES[0]); }
  function render() {
    var p = route();
    var nav = document.getElementById('nav'); nav.innerHTML = '';
    PAGES.forEach(function (x) {
      nav.appendChild(h('a', { href: '#/' + x.id, 'aria-current': x === p ? 'page' : null }, h('span', { class: 'no' }, x.no), h('span', { class: 't' }, x.t), h('span', { class: 's' }, x.s)));
    });
    var c = rec().counts;
    document.getElementById('dataChip').textContent = db.plan.length || db.files.length ? '예정 ' + c.plan + '로트 · PDF ' + c.files + '개 · 불합격 ' + c.fail + ' · 검사 누락 ' + (c.missing + c.wait) : '자료 없음';
    var b = document.getElementById('sampleBanner');
    b.hidden = !db.sample;
    b.textContent = '지금 보시는 것은 가상 샘플입니다(가짜 품번 QP-…, 로트 A26…, 손글씨처럼 그린 검사표 32장). 업로드 누락 · 중복 · 이름 어긋남 · 불합격을 일부러 심어 두었습니다. 실제 자료를 넣기 전에 설정의 「모든 자료 지우기」를 해 주세요.';
    main.innerHTML = '';
    add(main, p.fn());
    document.title = p.t + ' — 불량 제품 파악';
    save();
  }
  window.addEventListener('hashchange', function () { ui.drawMask = false; render(); main.focus(); window.scrollTo(0, 0); });
  var lastW = window.innerWidth;
  window.addEventListener('resize', function () { clearTimeout(render._r); render._r = setTimeout(function () { if (Math.abs(window.innerWidth - lastW) > 60 && route().id === 'read') { lastW = window.innerWidth; render(); } }, 300); });
  // 처음 열면 바로 체험할 수 있게 — 아무 자료도 없으면 샘플을 불러옵니다
  if (!db.plan.length && !db.files.length && !db.specs.length && !db.cleared) { loadSample(); }
  render();
})();
