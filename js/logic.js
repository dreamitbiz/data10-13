/* 불량 제품 파악 — 순수 로직 (브라우저·node 공용, 화면과 저장은 다른 파일)
   · 파일 이름 규칙 → 품번·로트·날짜 뽑기
   · 검사 예정 목록 · 스펙 기준표 엑셀의 머리행·열 찾기
   · 판독값 읽기(숫자·단위·OK/NG·빈칸·못 읽음) → 항목 판정 → 로트 판정
   · 예정 목록 ↔ 공유폴더 PDF 대조(업로드 누락·중복·이름 어긋남·예정에 없음)
   · 불합격 리스트 · 검사 누락 리스트 · 월별 요약
   · AI 판독 프롬프트(그림 첨부용)와 답(JSON) 읽기, 요약 프롬프트(품번 가림) */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.QCLogic = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';
  /* 판(版) — index.html 의 ?v= · app.js 의 APP_VERSION 과 같아야 합니다(scripts/bump-version.mjs 로 함께 올림).
     브라우저가 옛 logic.js 와 새 app.js 를 섞어 쓰면 app.js 가 이 값을 보고 계산을 멈춥니다. */
  var VERSION = '2026-10-27.1';

  // ── 작은 도구 ─────────────────────────────────────────────
  function str(v) { return v == null ? '' : String(v).trim(); }
  function round(x, d) { var p = Math.pow(10, d == null ? 4 : d); return Math.round(x * p) / p; }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function isNum(x) { return typeof x === 'number' && isFinite(x); }
  function fmtNum(x, d) {
    if (!isNum(x)) return '';
    var r = round(x, d == null ? 4 : d);
    return String(r);
  }
  function pctText(x, d) { return isNum(x) ? (x * 100).toFixed(d == null ? 1 : d) + '%' : '-'; }
  /* 전각 숫자·기호를 반각으로 */
  function halfWidth(s) {
    return String(s).replace(/[！-～]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).replace(/　/g, ' ');
  }
  /* 비교용 낱말 — 공백·밑줄·하이픈·괄호를 빼고 소문자로 */
  function key(s) { return halfWidth(str(s)).toLowerCase().replace(/[\s_\-·.()\[\]]/g, ''); }

  // ── 날짜 ─────────────────────────────────────────────────
  /* 여러 모양의 날짜 → 'YYYY-MM-DD'. 못 읽으면 ''. 엑셀 날짜(Date·일련번호)도 받습니다. */
  function toDate(v, refYear) {
    if (v == null || v === '') return '';
    if (v instanceof Date || Object.prototype.toString.call(v) === '[object Date]') {
      if (isNaN(v.getTime())) return '';
      var dd = new Date(v.getTime() + 12 * 3600 * 1000);   // 시간대 때문에 전날 23:59 로 들어오는 일이 있어 12시간을 더해 날짜만(data10-11 과 같은 방식)
      return ymd(dd.getFullYear(), dd.getMonth() + 1, dd.getDate());
    }
    if (typeof v === 'number' && v > 20000 && v < 80000) { // 엑셀 일련번호
      var d = new Date(Math.round((v - 25569) * 86400000));
      return d.getUTCFullYear() + '-' + pad(d.getUTCMonth() + 1) + '-' + pad(d.getUTCDate());
    }
    var s = halfWidth(str(v));
    var m;
    if ((m = /^(\d{4})[.\-\/년\s]+(\d{1,2})[.\-\/월\s]+(\d{1,2})/.exec(s))) return ymd(+m[1], +m[2], +m[3]);
    if ((m = /^(\d{4})(\d{2})(\d{2})$/.exec(s))) return ymd(+m[1], +m[2], +m[3]);
    if ((m = /^(\d{2})(\d{2})(\d{2})$/.exec(s))) return ymd(2000 + +m[1], +m[2], +m[3]);
    if ((m = /^(\d{2})[.\-\/](\d{1,2})[.\-\/](\d{1,2})$/.exec(s))) return ymd(2000 + +m[1], +m[2], +m[3]);
    if (refYear && (m = /^(\d{1,2})[.\-\/월](\d{1,2})일?$/.exec(s))) return ymd(refYear, +m[1], +m[2]);
    if (refYear && (m = /^(\d{2})(\d{2})$/.exec(s))) return ymd(refYear, +m[1], +m[2]);
    return '';
  }
  function ymd(y, mo, d) {
    if (mo < 1 || mo > 12 || d < 1 || d > 31 || y < 1990 || y > 2100) return '';
    var t = new Date(Date.UTC(y, mo - 1, d));
    if (t.getUTCMonth() !== mo - 1) return '';
    return y + '-' + pad(mo) + '-' + pad(d);
  }
  function monthOf(date) { return date ? date.slice(0, 7) : ''; }
  function monthLabel(m) { return m ? m.slice(0, 4) + '년 ' + (+m.slice(5, 7)) + '월' : '날짜 없음'; }

  // ── 설정 ─────────────────────────────────────────────────
  var DEFAULT_SETTINGS = {
    nameRule: '{품번}_{로트}_{날짜}',   // 파일 이름 규칙
    matchBy: 'lot',                    // 'lot' = 로트로 짝, 'partDate' = 품번+날짜로 짝
    inclusive: true,                   // 하한·상한 값과 같으면 합격
    blankAs: 'hold',                   // 'hold' = 빈 칸이 있으면 보류(검사 누락), 'ignore' = 적힌 칸만으로 판정
    nearPct: 10,                       // 공차 폭의 몇 % 안이면 「경계 근처」
    maskAlias: true                    // 요약 프롬프트에서 품번 가리기
  };
  function cleanSettings(p) {
    var s = {}, k;
    for (k in DEFAULT_SETTINGS) s[k] = DEFAULT_SETTINGS[k];
    if (!p || typeof p !== 'object') return s;
    if (str(p.nameRule)) s.nameRule = str(p.nameRule);
    if (p.matchBy === 'partDate' || p.matchBy === 'lot') s.matchBy = p.matchBy;
    if (typeof p.inclusive === 'boolean') s.inclusive = p.inclusive;
    if (p.blankAs === 'ignore' || p.blankAs === 'hold') s.blankAs = p.blankAs;
    var n = Number(p.nearPct); if (isFinite(n) && n >= 0 && n <= 50) s.nearPct = n;
    if (typeof p.maskAlias === 'boolean') s.maskAlias = p.maskAlias;
    return s;
  }

  // ── 파일 이름 규칙 ────────────────────────────────────────
  var TOKENS = { '품번': 'part', '로트': 'lot', '날짜': 'date', '검사일': 'date', '기타': 'any' };
  /* '{품번}_{로트}_{날짜}' → { re, fields, problems } */
  function compileRule(rule) {
    var r = str(rule) || DEFAULT_SETTINGS.nameRule, fields = [], problems = [], src = '^', last = 0, m;
    var tokRe = /\{([^}]+)\}/g;
    while ((m = tokRe.exec(r))) {
      src += escapeRe(r.slice(last, m.index));
      var f = TOKENS[m[1].trim()];
      if (!f) { problems.push('「{' + m[1] + '}」 는 모르는 칸입니다. {품번} {로트} {날짜} {기타} 만 씁니다.'); f = 'any'; }
      fields.push(f);
      src += f === 'date' ? '(\\d{4}[-.]?\\d{2}[-.]?\\d{2}|\\d{6})' : '(.+?)';
      last = tokRe.lastIndex;
    }
    src += escapeRe(r.slice(last)) + '$';
    if (fields.indexOf('lot') < 0 && fields.indexOf('part') < 0) problems.push('규칙에 {로트} 나 {품번} 이 있어야 예정 목록과 짝지을 수 있습니다.');
    return { re: new RegExp(src, 'i'), fields: fields, problems: problems, rule: r };
  }
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }
  /* 파일 이름 → { base, ok, part, lot, date } (확장자는 뗍니다) */
  function parseFileName(name, rule) {
    var c = rule && rule.re ? rule : compileRule(rule);
    var base = halfWidth(str(name)).replace(/^.*[\\/]/, '').replace(/\.pdf$/i, '').trim();
    var out = { name: str(name), base: base, ok: false, part: '', lot: '', date: '' };
    var m = c.re.exec(base);
    if (!m) return out;
    for (var i = 0; i < c.fields.length; i++) {
      var f = c.fields[i], v = (m[i + 1] || '').trim();
      if (f === 'date') { out.date = toDate(v); if (!out.date) return out; }
      else if (f !== 'any') out[f] = v;
    }
    out.ok = true;
    return out;
  }

  // ── 엑셀 머리행·열 찾기 ───────────────────────────────────
  var PLAN_FIELDS = [
    { id: 'date', label: '검사 예정일(생산일)', req: true, al: ['검사예정일', '예정일', '생산일', '생산일자', '출하일', '출하예정일', '검사일', '일자', '날짜', 'date'] },
    { id: 'part', label: '품번', req: true, al: ['품번', '품목코드', '품목번호', '제품코드', '부품번호', 'partno', 'part', 'pn', '자재코드'] },
    { id: 'lot', label: '로트', req: false, al: ['로트', '로트번호', 'lot', 'lotno', '제조번호', '시리얼', '관리번호'] },
    { id: 'name', label: '품명', req: false, al: ['품명', '제품명', '품목명', '부품명', 'name'] },
    { id: 'qty', label: '수량', req: false, al: ['수량', '생산수량', '출하수량', '검사수량', 'qty', '로트수량'] }
  ];
  var SPEC_FIELDS = [
    { id: 'part', label: '품번', req: true, al: ['품번', '품목코드', '제품코드', '부품번호', 'partno', 'part', 'pn'] },
    { id: 'item', label: '검사 항목', req: true, al: ['검사항목', '항목', '측정항목', '검사내용', 'item', '특성'] },
    { id: 'lower', label: '하한', req: false, al: ['하한', '하한값', '최소', 'min', 'lsl', '하한규격'] },
    { id: 'upper', label: '상한', req: false, al: ['상한', '상한값', '최대', 'max', 'usl', '상한규격'] },
    { id: 'nominal', label: '기준값', req: false, al: ['기준값', '기준', '공칭', '공칭값', '규격값', 'nominal', '중심값'] },
    { id: 'tol', label: '공차(±)', req: false, al: ['공차', '공차±', '허용차', 'tol', 'tolerance'] },
    { id: 'unit', label: '단위', req: false, al: ['단위', 'unit'] },
    { id: 'kind', label: '판정 방식', req: false, al: ['판정방식', '판정', '방식', '구분', 'type'] }
  ];
  function matchFieldIn(fields, h) {
    var k = key(h).replace(/\(.*$/, '');
    if (!k) return '';
    var best = '', bestLen = 0;
    fields.forEach(function (f) {
      f.al.forEach(function (a) {
        var ak = key(a);
        if (k === ak && ak.length + 100 > bestLen) { best = f.id; bestLen = ak.length + 100; }
        else if (k.indexOf(ak) === 0 && ak.length >= 2 && ak.length > bestLen) { best = f.id; bestLen = ak.length; }
      });
    });
    return best;
  }
  /* aoa(배열의 배열)에서 머리행 찾기 — 앞 15줄 가운데 필수 칸을 가장 많이 맞춘 줄 */
  function detectColumns(aoa, fields) {
    var best = { headerRow: -1, map: {}, score: 0 };
    for (var r = 0; r < Math.min(15, aoa.length); r++) {
      var row = aoa[r] || [], map = {}, score = 0;
      for (var c = 0; c < row.length; c++) {
        var f = matchFieldIn(fields, row[c]);
        if (f && map[f] == null) { map[f] = c; score += fields.filter(function (x) { return x.id === f; })[0].req ? 3 : 1; }
      }
      if (score > best.score) best = { headerRow: r, map: map, score: score };
    }
    var missing = fields.filter(function (f) { return f.req && best.map[f.id] == null; }).map(function (f) { return f.label; });
    return { headerRow: best.headerRow, map: best.map, missing: missing, header: best.headerRow >= 0 ? (aoa[best.headerRow] || []).map(str) : [] };
  }
  /* 화면에서 고른 열 연결을 덮어쓰고 「못 찾은 필수 칸」을 다시 셉니다 */
  function applyOverride(det, override, fields) {
    if (override) Object.keys(override).forEach(function (k) { if (override[k] == null) delete det.map[k]; else det.map[k] = override[k]; });
    det.missing = fields.filter(function (f) { return f.req && det.map[f.id] == null; }).map(function (f) { return f.label; });
  }
  function isTotalRow(row) { return (row || []).some(function (v) { return /^(합\s*계|소\s*계|총\s*계|total)$/i.test(str(v)); }); }
  function cell(row, map, f) { return map[f] == null ? null : row[map[f]]; }

  /* 검사 예정 목록 aoa → { rows, warnings, det } */
  function parsePlan(aoa, override) {
    var det = detectColumns(aoa, PLAN_FIELDS);
    applyOverride(det, override, PLAN_FIELDS);
    var rows = [], warnings = [];
    if (det.headerRow < 0) return { rows: rows, warnings: ['머리행(품번·예정일 칸)을 찾지 못했습니다.'], det: det };
    var refYear = 0;
    for (var r = det.headerRow + 1; r < aoa.length; r++) {
      var row = aoa[r] || [];
      if (!row.some(function (v) { return str(v) !== ''; }) || isTotalRow(row)) continue;
      var part = str(cell(row, det.map, 'part')), lot = str(cell(row, det.map, 'lot'));
      var date = toDate(cell(row, det.map, 'date'), refYear);
      if (date) refYear = +date.slice(0, 4);
      if (!part) { warnings.push({ row: r + 1, msg: '품번이 비어 건너뜁니다.' }); continue; }
      if (!date) warnings.push({ row: r + 1, msg: '예정일을 읽지 못했습니다(' + str(cell(row, det.map, 'date')) + '). 월별 요약에서 「날짜 없음」으로 셉니다.' });
      var q = parseNumber(cell(row, det.map, 'qty'));
      rows.push({ date: date, part: part, lot: lot, name: str(cell(row, det.map, 'name')), qty: q.ok ? q.value : null });
    }
    // 같은 로트가 두 번 적힌 경우
    var seen = {};
    rows.forEach(function (x, i) {
      var k = planKey(x, 'lot');
      if (x.lot && seen[k] != null) warnings.push({ row: 0, msg: '예정 목록에 로트 「' + x.lot + '」 가 두 번 있습니다. 하나로 봅니다.' });
      seen[k] = i;
    });
    var uniq = rows.filter(function (x, i) { return !x.lot || seen[planKey(x, 'lot')] === i; });
    return { rows: uniq, warnings: warnings, det: det };
  }
  function planKey(p, matchBy) { return matchBy === 'partDate' || !p.lot ? key(p.part) + '|' + (p.date || '') : key(p.lot); }

  /* 스펙 기준표 aoa → { rows, warnings, det } */
  function parseSpec(aoa, override) {
    var det = detectColumns(aoa, SPEC_FIELDS);
    applyOverride(det, override, SPEC_FIELDS);
    var rows = [], warnings = [];
    if (det.headerRow < 0) return { rows: rows, warnings: ['머리행(품번·검사 항목 칸)을 찾지 못했습니다.'], det: det };
    var lastPart = '';
    for (var r = det.headerRow + 1; r < aoa.length; r++) {
      var row = aoa[r] || [];
      if (!row.some(function (v) { return str(v) !== ''; })) continue;
      var part = str(cell(row, det.map, 'part')) || lastPart; // 병합 셀처럼 품번이 위에만 있는 표
      lastPart = part;
      var sp = cleanSpec({
        part: part, item: cell(row, det.map, 'item'), lower: cell(row, det.map, 'lower'), upper: cell(row, det.map, 'upper'),
        nominal: cell(row, det.map, 'nominal'), tol: cell(row, det.map, 'tol'), unit: cell(row, det.map, 'unit'), kind: cell(row, det.map, 'kind')
      });
      if (sp.error) { warnings.push({ row: r + 1, msg: sp.error }); if (!sp.item) continue; }
      rows.push(sp);
    }
    return { rows: rows, warnings: warnings, det: det };
  }
  /* 스펙 한 줄 정리 — 기준값±공차만 있으면 하한·상한을 계산합니다 */
  function cleanSpec(p) {
    var sp = { part: str(p.part), item: str(p.item), lower: null, upper: null, nominal: null, unit: str(p.unit), kind: 'num', error: '' };
    var kind = key(p.kind);
    if (/^(ok|okng|육안|외관|유무|합불)/.test(kind)) sp.kind = 'okng';
    var lo = parseNumber(p.lower), hi = parseNumber(p.upper), no = parseNumber(p.nominal);
    var tolRaw = halfWidth(str(p.tol)).replace(/^±/, '');
    var tol = parseNumber(tolRaw);
    if (lo.ok) sp.lower = lo.value;
    if (hi.ok) sp.upper = hi.value;
    if (no.ok) sp.nominal = no.value;
    if (no.ok && tol.ok && sp.lower == null && sp.upper == null) { sp.lower = round(no.value - Math.abs(tol.value), 6); sp.upper = round(no.value + Math.abs(tol.value), 6); }
    if (!sp.unit) sp.unit = lo.unit || hi.unit || no.unit || '';
    if (!sp.item) sp.error = '검사 항목 이름이 비어 있습니다.';
    else if (sp.kind === 'num' && sp.lower == null && sp.upper == null) {
      if (/^(ok|ng|양호|합격)/i.test(str(p.lower) + str(p.upper) + str(p.nominal))) sp.kind = 'okng';
      else sp.error = '「' + sp.item + '」 에 하한·상한(또는 기준값과 공차)이 없어 판정할 수 없습니다. OK/NG 항목이면 판정 방식을 「OK/NG」로 적어 주세요.';
    }
    if (sp.lower != null && sp.upper != null && sp.lower > sp.upper) { var t = sp.lower; sp.lower = sp.upper; sp.upper = t; sp.error = '「' + sp.item + '」 하한이 상한보다 커서 바꿔 넣었습니다.'; }
    return sp;
  }
  function specsFor(specs, part) {
    var k = key(part);
    return (specs || []).filter(function (s) { return key(s.part) === k; });
  }
  function specText(s) {
    if (s.kind === 'okng') return 'OK/NG';
    var u = s.unit ? ' ' + s.unit : '';
    if (s.lower != null && s.upper != null) return fmtNum(s.lower) + ' ~ ' + fmtNum(s.upper) + u;
    if (s.lower != null) return fmtNum(s.lower) + u + ' 이상';
    if (s.upper != null) return fmtNum(s.upper) + u + ' 이하';
    return '-';
  }

  // ── 값 읽기 · 단위 ────────────────────────────────────────
  var UNITS = {
    mm: ['len', 1], '㎜': ['len', 1], cm: ['len', 10], '㎝': ['len', 10], m: ['len', 1000], um: ['len', 0.001], 'μm': ['len', 0.001], 'µm': ['len', 0.001], '㎛': ['len', 0.001],
    g: ['mass', 1], kg: ['mass', 1000], '㎏': ['mass', 1000], mg: ['mass', 0.001]
  };
  function unitInfo(u) {
    var k = str(u).replace(/\s/g, '');
    if (!k) return null;
    var hit = UNITS[k] || UNITS[k.toLowerCase()];
    return hit ? { fam: hit[0], f: hit[1] } : { fam: 'other:' + k.toLowerCase(), f: 1 };
  }
  /* 손으로 적은 값 → { ok, value, unit, raw, blank, okng } */
  function parseNumber(v) {
    var out = { ok: false, value: null, unit: '', raw: v == null ? '' : String(v), blank: false, okng: '' };
    if (typeof v === 'number') { if (isFinite(v)) { out.ok = true; out.value = v; } return out; }
    var s = halfWidth(str(v)).replace(/\s+/g, '');
    if (!s || /^[-–—/]$/.test(s) || /^(미측정|없음|n\/?a)$/i.test(s)) { out.blank = true; return out; }
    if (/^(ok|o\.k|양호|합격|양|○|◯|o|pass|good)$/i.test(s)) { out.okng = 'OK'; return out; }
    if (/^(ng|n\.g|불량|불합격|불|×|x|✕|fail)$/i.test(s)) { out.okng = 'NG'; return out; }
    var m = /^([+\-−]?)(\d+(?:[.,]\d+)*|\.\d+)([a-zA-Zµμ㎜㎝㎛㎏°%]*)$/.exec(s);
    if (!m) return out;
    var num = m[2];
    if (/^\d{1,3}(,\d{3})+(\.\d+)?$/.test(num)) num = num.replace(/,/g, '');   // 1,234.5
    else if (/^\d+,\d+$/.test(num)) num = num.replace(',', '.');              // 12,5 → 12.5 (손글씨 쉼표)
    if (!/^(\d+(\.\d+)?|\.\d+)$/.test(num)) return out;
    out.value = Number(num) * (m[1] && m[1] !== '+' ? -1 : 1);
    out.unit = m[3] || '';
    out.ok = isFinite(out.value);
    return out;
  }

  // ── 판정 ─────────────────────────────────────────────────
  var EPS = 1e-9;
  /* 항목 하나 판정 → { status: 'pass'|'fail'|'blank'|'unread', value, msg, near, side } */
  function judgeItem(spec, raw, settings) {
    var S = cleanSettings(settings);
    var p = parseNumber(raw);
    var r = { status: 'unread', value: null, msg: '', near: false, side: '', raw: p.raw };
    if (p.blank || (p.raw === '' && !p.okng)) { r.status = 'blank'; r.msg = '빈 칸'; return r; }
    if (spec.kind === 'okng') {
      if (p.okng) { r.status = p.okng === 'OK' ? 'pass' : 'fail'; r.value = p.okng; r.msg = p.okng === 'NG' ? 'NG 로 적힘' : ''; return r; }
      r.msg = 'OK/NG 로 읽지 못함'; return r;
    }
    if (p.okng) { r.msg = '숫자 항목인데 ' + p.okng + ' 로 적힘'; return r; }
    if (!p.ok) { r.msg = '숫자로 읽지 못함'; return r; }
    var v = p.value;
    if (p.unit) {
      var a = unitInfo(p.unit), b = unitInfo(spec.unit);
      if (b && a.fam === b.fam) v = round(v * a.f / b.f, 9);
      else if (!b && a.fam !== 'len') { r.msg = '단위 「' + p.unit + '」 가 기준표에 없음'; return r; }
      else if (b && a.fam !== b.fam) { r.msg = '단위가 기준(' + spec.unit + ')과 다름: ' + p.unit; return r; }
    }
    r.value = v;
    var lo = spec.lower, hi = spec.upper, tolBand = (lo != null && hi != null) ? hi - lo : null;
    var e = EPS * Math.max(1, Math.abs(v));
    var below = lo != null && (S.inclusive ? v < lo - e : v <= lo + e);
    var above = hi != null && (S.inclusive ? v > hi + e : v >= hi - e);
    if (below) { r.status = 'fail'; r.side = 'low'; r.msg = '하한 ' + fmtNum(lo) + ' 보다 ' + fmtNum(round(lo - v, 6)) + ' 작음'; return r; }
    if (above) { r.status = 'fail'; r.side = 'high'; r.msg = '상한 ' + fmtNum(hi) + ' 보다 ' + fmtNum(round(v - hi, 6)) + ' 큼'; return r; }
    r.status = 'pass';
    if (tolBand && S.nearPct > 0) {
      var nd = tolBand * S.nearPct / 100;
      if (v - lo <= nd + e || hi - v <= nd + e) { r.near = true; r.msg = '경계 근처'; }
    }
    return r;
  }
  /* 로트 하나 판정. values = { 항목: 적힌 값 } → { verdict: 'pass'|'fail'|'hold'|'nospec', items: [...], fails, blanks, unreads } */
  function judgeLot(specs, values, settings) {
    var S = cleanSettings(settings);
    values = values || {};
    if (!specs.length) return { verdict: 'nospec', items: [], fails: [], blanks: [], unreads: [], msg: '이 품번의 스펙 기준이 없습니다.' };
    var items = specs.map(function (sp) {
      var raw = lookupValue(values, sp.item);
      var j = judgeItem(sp, raw, S);
      j.item = sp.item; j.spec = specText(sp); j.unit = sp.unit;
      return j;
    });
    var fails = items.filter(function (x) { return x.status === 'fail'; });
    var blanks = items.filter(function (x) { return x.status === 'blank'; });
    var unreads = items.filter(function (x) { return x.status === 'unread'; });
    var verdict;
    if (fails.length) verdict = 'fail';                                   // 한 항목이라도 벗어나면 불합격(빈 칸이 있어도)
    else if (unreads.length) verdict = 'hold';                            // 못 읽은 칸 → 사람이 확인
    else if (blanks.length && (S.blankAs === 'hold' || blanks.length === items.length)) verdict = 'hold';
    else verdict = 'pass';
    return { verdict: verdict, items: items, fails: fails, blanks: blanks, unreads: unreads, msg: '' };
  }
  function lookupValue(values, item) {
    if (Object.prototype.hasOwnProperty.call(values, item)) return values[item];
    var k = key(item);
    for (var x in values) if (key(x) === k) return values[x];
    return '';
  }
  var VERDICT_LABEL = { pass: '합격', fail: '불합격', hold: '보류', nospec: '기준 없음', wait: '판독 대기', missing: '업로드 누락' };

  // ── 예정 목록 ↔ 공유폴더 PDF 대조 ───────────────────────
  /* plan: [{date, part, lot}], files: [{id, name}], readings: { fileId: {values, part?, lot?, date?} }
     → { rows: 예정별 결과, extra: 예정에 없는 파일, dupes, badNames, counts } */
  function reconcile(plan, files, readings, specs, settings) {
    var S = cleanSettings(settings), rule = compileRule(S.nameRule);
    readings = readings || {};
    var byKey = {}, rows = [];
    (plan || []).forEach(function (p) {
      var k = planKey(p, S.matchBy);
      var row = { plan: p, key: k, files: [], file: null, reading: null, judge: null, status: 'missing', notes: [] };
      byKey[k] = row; rows.push(row);
    });
    // 로트 낱말(느슨한 짝 찾기용) — 긴 것부터
    var lotKeys = rows.filter(function (r) { return r.plan.lot; }).map(function (r) { return { k: key(r.plan.lot), row: r }; }).sort(function (a, b) { return b.k.length - a.k.length; });
    var extra = [], badNames = [];
    (files || []).forEach(function (f) {
      var pn = parseFileName(f.name, rule), row = null, how = '';
      var rd = readings[f.id];
      var meta = { part: (rd && rd.part) || pn.part, lot: (rd && rd.lot) || pn.lot, date: (rd && rd.date) || pn.date };
      if (pn.ok || (rd && (rd.lot || rd.part))) {
        row = byKey[planKey(meta, S.matchBy)] || null;
        how = pn.ok ? 'name' : 'reading';
      }
      if (!row && S.matchBy === 'lot') {               // 이름 규칙이 어긋나도 이름 안에 예정 로트가 있으면 짝
        var fk = key(pn.base);
        for (var i = 0; i < lotKeys.length; i++) if (lotKeys[i].k && fk.indexOf(lotKeys[i].k) >= 0) { row = lotKeys[i].row; how = 'loose'; break; }
      }
      if (!pn.ok) badNames.push({ file: f, matched: row ? (row.plan.lot || row.plan.part) : '' });
      var info = { file: f, parsed: pn, how: how };
      if (row) {
        row.files.push(info);
        if (row.plan.part && pn.ok && pn.part && key(pn.part) !== key(row.plan.part)) row.notes.push('파일 이름의 품번(' + pn.part + ')이 예정 목록(' + row.plan.part + ')과 다름');
      } else extra.push(info);
    });
    var dupes = [];
    rows.forEach(function (row) {
      if (!row.files.length) { row.status = 'missing'; return; }
      if (row.files.length > 1) {
        dupes.push(row);
        row.notes.push('같은 로트 파일 ' + row.files.length + '개');
      }
      // 판독한 파일을 대표로(여럿이면 나중에 판독한 것)
      var withR = row.files.filter(function (x) { return isDone(readings[x.file.id]); });
      withR.sort(function (a, b) { return str(readings[a.file.id].at) < str(readings[b.file.id].at) ? -1 : 1; });
      var pick = withR.length ? withR[withR.length - 1] : row.files[0];
      row.file = pick.file;
      row.reading = readings[pick.file.id] || null;
      if (!isDone(row.reading)) { row.status = 'wait'; return; }
      row.judge = judgeLot(specsFor(specs, row.plan.part), row.reading.values, S);
      row.status = row.judge.verdict;
      if (withR.length > 1) {
        var vs = withR.map(function (x) { return judgeLot(specsFor(specs, row.plan.part), readings[x.file.id].values, S).verdict; });
        if (vs.some(function (v) { return v !== vs[0]; })) row.notes.push('중복 파일끼리 판정이 다름(' + vs.map(function (v) { return VERDICT_LABEL[v]; }).join(' / ') + ')');
      }
      if (pick.how === 'loose') row.notes.push('파일 이름이 규칙과 달라 로트로 짝지음');
    });
    var counts = { plan: rows.length, files: (files || []).length, missing: 0, wait: 0, pass: 0, fail: 0, hold: 0, nospec: 0, extra: extra.length, dupes: dupes.length, badNames: badNames.length };
    rows.forEach(function (r) { counts[r.status]++; });
    return { rows: rows, extra: extra, dupes: dupes, badNames: badNames, counts: counts, rule: rule };
  }

  /* 판독 끝난 기록인가 — 옮기는 중(done:false)이면 아직 판독 대기로 봅니다 */
  function isDone(r) { return !!(r && r.values && r.done !== false); }

  /* 불합격 리스트 — 항목마다 한 줄 */
  function failList(rec) {
    var out = [];
    rec.rows.forEach(function (r) {
      if (r.status !== 'fail') return;
      r.judge.fails.forEach(function (it) {
        out.push({ date: r.plan.date, part: r.plan.part, name: r.plan.name, lot: r.plan.lot, qty: r.plan.qty, item: it.item, spec: it.spec, raw: it.raw, value: it.value, msg: it.msg, file: r.file ? r.file.name : '', failCount: r.judge.fails.length });
      });
    });
    return out;
  }
  /* 검사 누락 리스트 — 업로드 누락 · 판독 대기 · 빈 칸(기록 누락) · 못 읽은 칸 · 기준 없음 */
  function missingList(rec) {
    var out = [];
    rec.rows.forEach(function (r) {
      var base = { date: r.plan.date, part: r.plan.part, name: r.plan.name, lot: r.plan.lot, file: r.file ? r.file.name : '' };
      function push(type, detail) { var o = {}; for (var k in base) o[k] = base[k]; o.type = type; o.detail = detail; out.push(o); }
      if (r.status === 'missing') push('업로드 누락', '공유폴더에 이 로트의 검사표 PDF 가 없습니다.');
      else if (r.status === 'wait') push('판독 대기', '검사표는 있으나 아직 값을 옮기지 않았습니다.');
      else if (r.judge) {
        if (r.judge.verdict === 'nospec') push('기준 없음', '스펙 기준표에 품번 ' + r.plan.part + ' 가 없습니다.');
        if (r.judge.blanks.length) push('검사 항목 누락', '빈 칸: ' + r.judge.blanks.map(function (x) { return x.item; }).join(', '));
        if (r.judge.unreads.length) push('판독 확인 필요', r.judge.unreads.map(function (x) { return x.item + '(' + (x.raw || '') + ' — ' + x.msg + ')'; }).join(', '));
      }
    });
    return out;
  }
  /* 월별 요약 — 예정일 기준 */
  function monthly(rec) {
    var map = {};
    rec.rows.forEach(function (r) {
      var m = monthOf(r.plan.date);
      var o = map[m] || (map[m] = { month: m, label: monthLabel(m), plan: 0, uploaded: 0, judged: 0, pass: 0, fail: 0, hold: 0, wait: 0, missing: 0, nospec: 0, failQty: 0 });
      o.plan++;
      if (r.status !== 'missing') o.uploaded++;
      o[r.status]++;
      if (r.status === 'pass' || r.status === 'fail') o.judged++;
      if (r.status === 'fail' && isNum(r.plan.qty)) o.failQty += r.plan.qty;
    });
    return Object.keys(map).sort().map(function (k) {
      var o = map[k];
      o.failRate = o.judged ? o.fail / o.judged : null;
      o.uploadRate = o.plan ? o.uploaded / o.plan : null;
      return o;
    });
  }
  /* 품번별 · 항목별 불합격 */
  function byPart(rec) {
    var map = {};
    rec.rows.forEach(function (r) {
      var o = map[r.plan.part] || (map[r.plan.part] = { part: r.plan.part, name: r.plan.name, plan: 0, judged: 0, fail: 0, missing: 0 });
      o.plan++;
      if (r.status === 'pass' || r.status === 'fail') o.judged++;
      if (r.status === 'fail') o.fail++;
      if (r.status === 'missing') o.missing++;
    });
    return Object.keys(map).sort().map(function (k) { var o = map[k]; o.failRate = o.judged ? o.fail / o.judged : null; return o; });
  }
  function byItem(rec) {
    var map = {};
    rec.rows.forEach(function (r) {
      if (!r.judge) return;
      r.judge.items.forEach(function (it) {
        var k = r.plan.part + '\u0001' + it.item;
        var o = map[k] || (map[k] = { part: r.plan.part, item: it.item, spec: it.spec, n: 0, fail: 0, low: 0, high: 0, near: 0, blank: 0 });
        if (it.status === 'pass' || it.status === 'fail') o.n++;
        if (it.status === 'fail') { o.fail++; if (it.side === 'low') o.low++; if (it.side === 'high') o.high++; }
        if (it.near) o.near++;
        if (it.status === 'blank') o.blank++;
      });
    });
    return Object.keys(map).map(function (k) { return map[k]; }).sort(function (a, b) { return b.fail - a.fail || b.near - a.near || (a.part + a.item < b.part + b.item ? -1 : 1); });
  }

  // ── AI 판독 프롬프트 · 답 읽기 ────────────────────────────
  /* 그림 한 장(검사표 한 쪽)과 함께 보낼 프롬프트. 품번·회사 정보는 넣지 않고 항목 이름·단위만 넣습니다. */
  function buildReadPrompt(specs, opts) {
    opts = opts || {};
    var lines = specs.map(function (s, i) {
      return (i + 1) + '. ' + s.item + (s.kind === 'okng' ? ' — OK 또는 NG' : (s.unit ? ' — 단위 ' + s.unit : ''));
    });
    var tmpl = {};
    specs.forEach(function (s) { tmpl[s.item] = s.kind === 'okng' ? 'OK' : '12.34'; });
    return [
      '첨부한 그림은 현장에서 손으로 적은 제품 검사표 한 쪽이야.',
      '아래 검사 항목마다 그림에 적힌 값을 「적힌 그대로」 읽어 줘. 계산하거나 고치거나 합격·불합격을 판단하지 마.',
      '',
      '[검사 항목]',
      lines.join('\n'),
      '',
      '[지켜 줄 것]',
      '- 칸이 비어 있으면 "" 로, 글씨를 알아볼 수 없으면 "?" 로 적어 줘. 추측해서 채우지 마.',
      '- 확신이 낮은 항목은 "확신낮음" 목록에 항목 이름을 넣어 줘.',
      '- 단위가 적혀 있으면 값 뒤에 그대로 붙여 줘(예: 12.5mm).',
      '- 검사자 이름·서명·전화번호 같은 개인정보는 읽지도 적지도 마.',
      opts.withMeta === false ? '' : '- 검사표 위쪽의 로트 번호와 검사일도 읽어 줘(없으면 "").',
      '',
      '[답 형식] 아래 JSON 하나만, 다른 설명 없이 답해 줘.',
      JSON.stringify({ 로트: opts.withMeta === false ? undefined : 'A0000-00', 검사일: opts.withMeta === false ? undefined : '2026-01-31', 값: tmpl, 확신낮음: [] }, null, 2)
    ].filter(function (x) { return x !== ''; }).join('\n').replace(/\n\[/g, '\n\n[');
  }
  /* AI 답 → { ok, values, lowConf, lot, date, unknown: [모르는 항목], missing: [빠진 항목], error } */
  function parseAiReading(text, specs) {
    var out = { ok: false, values: {}, lowConf: [], lot: '', date: '', unknown: [], missing: [], error: '' };
    var t = str(text).replace(/```(?:json)?/gi, '');
    var a = t.indexOf('{'), b = t.lastIndexOf('}');
    if (a < 0 || b < a) { out.error = '답에서 JSON({ … })을 찾지 못했습니다.'; return out; }
    var j;
    try { j = JSON.parse(t.slice(a, b + 1)); }
    catch (e) {
      try { j = JSON.parse(t.slice(a, b + 1).replace(/,\s*([}\]])/g, '$1').replace(/[“”]/g, '"')); }
      catch (e2) { out.error = 'JSON 으로 읽지 못했습니다: ' + e.message; return out; }
    }
    var vals = j['값'] || j.values || j.value || j;
    var keys = {};
    specs.forEach(function (s) { keys[key(s.item)] = s.item; });
    Object.keys(vals || {}).forEach(function (k) {
      if (vals === j && /^(로트|lot|검사일|date|확신낮음|lowconf)$/i.test(k)) return;
      var item = keys[key(k)];
      var v = vals[k];
      v = v == null ? '' : typeof v === 'object' ? '' : String(v).trim();
      if (item) out.values[item] = v;
      else out.unknown.push(k);
    });
    specs.forEach(function (s) { if (!(s.item in out.values)) out.missing.push(s.item); });
    var lc = j['확신낮음'] || j.lowConf || [];
    if (Array.isArray(lc)) out.lowConf = lc.map(function (k) { return keys[key(k)] || str(k); }).filter(Boolean);
    out.lot = str(j['로트'] || j.lot);
    out.date = toDate(j['검사일'] || j.date);
    out.ok = Object.keys(out.values).length > 0;
    if (!out.ok) out.error = '검사 항목과 맞는 값이 하나도 없습니다. 항목 이름을 확인해 주세요.';
    return out;
  }

  // ── 요약 프롬프트(품번 가림) ──────────────────────────────
  function aliasMap(parts) {
    var m = {}, i = 0;
    parts.forEach(function (p) { if (p && !m[p]) m[p] = '제품' + (++i); });
    return m;
  }
  function buildSummaryPrompt(rec, opts) {
    opts = opts || {};
    var mask = opts.mask !== false;
    var mon = monthly(rec), items = byItem(rec).filter(function (x) { return x.fail || x.near; }).slice(0, 15), parts = byPart(rec);
    var amap = mask ? aliasMap(parts.map(function (p) { return p.part; })) : {};
    function P(p) { return mask ? (amap[p] || p) : p; }
    var c = rec.counts;
    var L = [];
    L.push('너는 제조 품질 담당자를 돕는 보조야. 아래는 수기 검사표를 옮겨 판정한 결과의 「계산된 사실」이야. 사실 밖의 숫자를 만들지 말고, 원인은 「추정」이라고 표시해 줘.');
    L.push('');
    L.push('[전체]');
    L.push('- 검사 예정 로트 ' + c.plan + '건 · 공유폴더 PDF ' + c.files + '개');
    L.push('- 합격 ' + c.pass + ' · 불합격 ' + c.fail + ' · 보류 ' + c.hold + ' · 판독 대기 ' + c.wait + ' · 업로드 누락 ' + c.missing + ' · 기준 없음 ' + c.nospec);
    L.push('- 중복 업로드 ' + c.dupes + '건 · 이름 규칙 어긋남 ' + c.badNames + '건 · 예정에 없는 파일 ' + c.extra + '개');
    L.push('');
    L.push('[월별] (불합격률 = 불합격 ÷ 판정된 로트)');
    mon.forEach(function (m) { L.push('- ' + m.label + ': 예정 ' + m.plan + ', 업로드 ' + m.uploaded + ', 판정 ' + m.judged + ', 불합격 ' + m.fail + ' (' + pctText(m.failRate) + '), 업로드 누락 ' + m.missing + ', 판독 대기 ' + m.wait); });
    L.push('');
    L.push('[품번별]');
    parts.forEach(function (p) { L.push('- ' + P(p.part) + ': 예정 ' + p.plan + ', 판정 ' + p.judged + ', 불합격 ' + p.fail + ' (' + pctText(p.failRate) + '), 업로드 누락 ' + p.missing); });
    if (items.length) {
      L.push('');
      L.push('[불합격·경계 근처가 많은 항목]');
      items.forEach(function (x) { L.push('- ' + P(x.part) + ' / ' + x.item + ' (기준 ' + x.spec + '): 판정 ' + x.n + '건 중 불합격 ' + x.fail + '(하한 밑 ' + x.low + ', 상한 위 ' + x.high + '), 경계 근처 ' + x.near + ', 빈 칸 ' + x.blank); });
    }
    L.push('');
    L.push('[부탁]');
    L.push('1. 이번 기간의 합불 현황을 보고용으로 3~5줄로 요약해 줘.');
    L.push('2. 불합격이 몰린 품번·항목과 그 방향(하한 밑/상한 위)을 짚고, 현장에서 먼저 확인할 것을 「추정」으로 3가지 이내 제안해 줘.');
    L.push('3. 업로드 누락·판독 대기·빈 칸처럼 「검사 기록이 빠진 것」을 줄이기 위한 운영 방법을 2가지 제안해 줘.');
    if (mask) L.push('(제품 이름은 「제품1」 같은 별칭으로 가렸어. 답에서도 별칭을 그대로 써 줘.)');
    return { text: L.join('\n'), map: amap };
  }
  /* 별칭 → 원래 이름 */
  function unmask(text, map) {
    var t = String(text || '');
    var pairs = Object.keys(map || {}).map(function (k) { return [map[k], k]; }).sort(function (a, b) { return b[0].length - a[0].length; });
    pairs.forEach(function (p) { t = t.split(p[0]).join(p[1]); });
    return t;
  }

  // ── 저장 데이터 ──────────────────────────────────────────
  function emptyDb() { return { v: 1, cleared: false, plan: [], planFile: '', specs: [], specFile: '', files: [], readings: {}, settings: cleanSettings({}), aiNote: '', masks: [], sample: false }; }
  function restoreDb(o) {
    var d = emptyDb();
    if (!o || typeof o !== 'object') return d;
    if (Array.isArray(o.plan)) d.plan = o.plan.filter(function (p) { return p && p.part; });
    if (Array.isArray(o.specs)) d.specs = o.specs.filter(function (s) { return s && s.item; });
    if (Array.isArray(o.files)) d.files = o.files.filter(function (f) { return f && f.id && f.name; });
    if (o.readings && typeof o.readings === 'object') d.readings = o.readings;
    if (Array.isArray(o.masks)) d.masks = o.masks.filter(function (m) { return m && isNum(m.x) && isNum(m.y) && isNum(m.w) && isNum(m.h); });
    d.settings = cleanSettings(o.settings);
    d.cleared = !!o.cleared;
    d.planFile = str(o.planFile); d.specFile = str(o.specFile); d.aiNote = str(o.aiNote); d.sample = !!o.sample;
    return d;
  }
  function fileId(name, size) { return key(name) + ':' + (size || 0); }

  return {
    VERSION: VERSION,
    str: str, key: key, round: round, fmtNum: fmtNum, pctText: pctText, halfWidth: halfWidth, toDate: toDate, monthOf: monthOf, monthLabel: monthLabel,
    DEFAULT_SETTINGS: DEFAULT_SETTINGS, cleanSettings: cleanSettings, compileRule: compileRule, parseFileName: parseFileName,
    PLAN_FIELDS: PLAN_FIELDS, SPEC_FIELDS: SPEC_FIELDS, detectColumns: detectColumns, parsePlan: parsePlan, parseSpec: parseSpec, cleanSpec: cleanSpec,
    specsFor: specsFor, specText: specText, parseNumber: parseNumber, unitInfo: unitInfo, judgeItem: judgeItem, judgeLot: judgeLot,
    VERDICT_LABEL: VERDICT_LABEL, planKey: planKey, reconcile: reconcile, failList: failList, missingList: missingList, monthly: monthly, byPart: byPart, byItem: byItem,
    buildReadPrompt: buildReadPrompt, parseAiReading: parseAiReading, buildSummaryPrompt: buildSummaryPrompt, aliasMap: aliasMap, unmask: unmask,
    emptyDb: emptyDb, restoreDb: restoreDb, fileId: fileId, isDone: isDone
  };
});
