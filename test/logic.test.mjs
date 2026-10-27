// 실행: node test/logic.test.mjs   (의존성 없음 — vendor 의 SheetJS 만 씀)
// 실제 검사표 PDF 는 아직 받지 않았습니다(기획서 10장 ①). 여기서는 작은 가상 값과 scripts/make-samples.py 로 만든 가상 샘플로 검사합니다.
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const L = require('../js/logic.js');
const Sample = require('../js/sample-data.js');
const Pdfs = require('../js/sample-pdfs.js');
const XLSX = require('../vendor/xlsx.full.min.js');
const E = require('../js/ai-endpoint.js');

let passed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log('  ok  ' + name); }
  catch (e) { console.error('  FAIL ' + name + '\n       ' + e.message); process.exitCode = 1; }
}
const aoaOf = (file) => {
  const wb = XLSX.read(readFileSync(new URL('../samples/' + file, import.meta.url)), { type: 'buffer', cellDates: true });
  return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, raw: true, defval: null });
};
// 샘플 파일 목록을 앱과 같은 모양으로
const sampleFiles = () => Sample.files.map(f => ({ id: L.fileId(f.name, f.size), name: f.name, size: f.size }));
const sampleReadings = () => {
  const out = {};
  Sample.files.forEach(f => { const r = Sample.readings[f.name]; if (r) out[L.fileId(f.name, f.size)] = JSON.parse(JSON.stringify(r)); });
  return out;
};
const spec = (o) => L.cleanSpec(Object.assign({ part: 'P', item: '항목' }, o));

console.log('날짜 · 파일 이름 규칙');
test('여러 모양의 날짜를 YYYY-MM-DD 로', () => {
  assert.equal(L.toDate('2026.08.07'), '2026-08-07');
  assert.equal(L.toDate('20260807'), '2026-08-07');
  assert.equal(L.toDate('260807'), '2026-08-07');
  assert.equal(L.toDate('2026년 8월 7일'), '2026-08-07');
  assert.equal(L.toDate('0921', 2026), '2026-09-21');
  assert.equal(L.toDate('2026-02-30'), '');       // 없는 날
  assert.equal(L.toDate(46241), '2026-08-07');    // 엑셀 일련번호
});
test('규칙 {품번}_{로트}_{날짜} 로 품번 · 로트 · 날짜를 뽑음', () => {
  const p = L.parseFileName('QP-2040_A2609-04_20260909.pdf', '{품번}_{로트}_{날짜}');
  assert.deepEqual([p.ok, p.part, p.lot, p.date], [true, 'QP-2040', 'A2609-04', '2026-09-09']);
  assert.equal(L.parseFileName('QP-1001_A2609-03_20260907(1).pdf', '{품번}_{로트}_{날짜}').ok, false);   // 두 번 올린 (1)
  assert.equal(L.parseFileName('QP1001 A2609-09 0921.pdf', '{품번}_{로트}_{날짜}').ok, false);          // 띄어쓰기 · 짧은 날짜
  assert.equal(L.parseFileName('스캔_20261015_001.pdf', '{품번}_{로트}_{날짜}').ok, false);
});
test('규칙을 바꿔도 동작 — 날짜가 앞, 하이픈 구분, 모르는 칸은 알려 줌', () => {
  const p = L.parseFileName('2026-09-09-A2609-04.pdf', '{날짜}-{로트}');
  assert.deepEqual([p.ok, p.lot, p.date], [true, 'A2609-04', '2026-09-09']);
  assert.equal(L.parseFileName('260909 A2609-04 검사.pdf', '{날짜} {로트} {기타}').date, '2026-09-09');
  assert.ok(L.compileRule('{품번}_{작업자}').problems.length >= 1);
  assert.ok(L.compileRule('{날짜}').problems.some(x => /로트/.test(x)));
});

console.log('엑셀 읽기');
test('검사 예정 목록 샘플 — 제목 줄 아래 머리행, 합계 줄 제외, 33로트', () => {
  const r = L.parsePlan(aoaOf('검사예정목록_샘플.xlsx'));
  assert.equal(r.det.headerRow, 2);
  assert.deepEqual(r.det.missing, []);
  assert.equal(r.rows.length, 33);
  assert.equal(r.rows.length, Sample.plan.length);
  assert.deepEqual(r.rows[0], Object.assign({}, Sample.plan[0]));
  assert.ok(!r.rows.some(x => /합계/.test(x.part)));
});
test('스펙 기준표 샘플 — 품번이 첫 줄에만 있어도 이어 받고, 기준값±공차를 하한·상한으로', () => {
  const r = L.parseSpec(aoaOf('스펙기준표_샘플.xlsx'));
  assert.equal(r.rows.length, 13);
  assert.equal(r.warnings.length, 0, JSON.stringify(r.warnings));
  const len = r.rows.find(x => x.part === 'QP-1001' && x.item === '전장');
  assert.deepEqual([len.lower, len.upper, len.unit], [119.7, 120.3, 'mm']);
  assert.equal(r.rows.find(x => x.part === 'QP-2040' && x.item === '외관').kind, 'okng');
  const run = r.rows.find(x => x.item === '흔들림');
  assert.deepEqual([run.lower, run.upper], [null, 0.03]);
  // 앱의 샘플 기준표(sample-data.js)와 같은 값
  Sample.specs.forEach(s => { const x = r.rows.find(y => y.part === s.part && y.item === s.item); assert.ok(x, s.item); assert.equal(x.lower, s.lower); assert.equal(x.upper, s.upper); });
});
test('열 연결을 화면에서 바꾸면 「못 찾은 필수 칸」을 다시 셈', () => {
  const aoa = [['날', '코드', '로트'], ['2026-09-01', 'QP-1', 'A1']];
  assert.deepEqual(L.parsePlan(aoa).det.missing.length, 2);
  const r = L.parsePlan(aoa, { date: 0, part: 1 });
  assert.deepEqual(r.det.missing, []);
  assert.deepEqual([r.rows[0].date, r.rows[0].part, r.rows[0].lot], ['2026-09-01', 'QP-1', 'A1']);
  assert.deepEqual(L.parsePlan(aoa, { date: 0, part: 1, lot: null }).rows[0].lot, '');
});
test('스펙 한 줄 점검 — 하한·상한이 없으면 알림, 뒤바뀌면 바로잡음', () => {
  assert.ok(spec({ unit: 'mm' }).error);
  const sw = spec({ lower: 5, upper: 3 });
  assert.deepEqual([sw.lower, sw.upper], [3, 5]);
  assert.equal(spec({ nominal: '10', tol: '±0.2' }).upper, 10.2);
});

console.log('값 읽기 · 판정');
test('손글씨 값 읽기 — 단위 · 쉼표 소수점 · 천 단위 · 전각 · OK/NG · 빈 칸 · 못 읽음', () => {
  assert.deepEqual([L.parseNumber('52.06mm').value, L.parseNumber('52.06mm').unit], [52.06, 'mm']);
  assert.equal(L.parseNumber('3,05').value, 3.05);
  assert.equal(L.parseNumber('1,234.5').value, 1234.5);
  assert.equal(L.parseNumber('－０.０２').value, -0.02);
  assert.equal(L.parseNumber('ok').okng, 'OK');
  assert.equal(L.parseNumber('×').okng, 'NG');
  assert.equal(L.parseNumber('-').blank, true);
  assert.equal(L.parseNumber('').blank, true);
  assert.equal(L.parseNumber('25?.3').ok, false);
});
test('경계값 — 하한·상한과 같으면 합격(기본), 「경계 미포함」이면 불합격, 소수 오차 없음', () => {
  const s = spec({ lower: 8.0, upper: 8.1, unit: 'mm' });
  assert.equal(L.judgeItem(s, '8.10').status, 'pass');
  assert.equal(L.judgeItem(s, '8.00').status, 'pass');
  assert.equal(L.judgeItem(s, '8.10', { inclusive: false }).status, 'fail');
  assert.equal(L.judgeItem(s, '8.101').status, 'fail');
  assert.equal(L.judgeItem(s, '7.98').side, 'low');
  // 0.1 + 0.2 같은 소수 오차: 기준값 0.2 ± 0.1 → 상한 0.30000000000000004 가 아니라 0.3
  assert.equal(L.judgeItem(spec({ nominal: 0.2, tol: 0.1 }), '0.3').status, 'pass');
  // 엑셀 수식으로 만든 기준(=0.1+0.2 → 0.30000000000000004)과 같은 값도 합격
  assert.equal(L.judgeItem({ kind: 'num', lower: 0.1 + 0.2, upper: 1, unit: '' }, '0.3').status, 'pass');
});
test('단위 — 같은 길이 단위는 바꿔 비교, 다른 종류면 「판독 확인 필요」', () => {
  const s = spec({ lower: 12, upper: 13, unit: 'mm' });
  assert.equal(L.judgeItem(s, '1.25cm').status, 'pass');
  assert.equal(L.judgeItem(s, '1.25cm').value, 12.5);
  assert.equal(L.judgeItem(s, '12.5g').status, 'unread');
  assert.equal(L.judgeItem(spec({ lower: 210, upper: 230, unit: 'g' }), '0.22kg').status, 'pass');
});
test('상한만 있는 항목 · OK/NG 항목 · 경계 근처 표시', () => {
  const run = spec({ upper: 0.03, unit: 'mm' });
  assert.equal(L.judgeItem(run, '0.031').status, 'fail');
  assert.equal(L.judgeItem(run, '0.000').status, 'pass');
  const vis = spec({ kind: 'OK/NG' });
  assert.equal(L.judgeItem(vis, 'NG').status, 'fail');
  assert.equal(L.judgeItem(vis, '12.3').status, 'unread');
  assert.equal(L.judgeItem(spec({ lower: 0, upper: 10 }), '9.5').near, true);   // 공차 폭 10% 안
  assert.equal(L.judgeItem(spec({ lower: 0, upper: 10 }), '5').near, false);
});
test('로트 판정 — 한 항목이라도 벗어나면 불합격, 빈 칸은 보류(설정으로 무시 가능), 못 읽음은 보류', () => {
  const specs = [spec({ item: 'A', lower: 1, upper: 2 }), spec({ item: 'B', lower: 1, upper: 2 }), spec({ item: 'C', kind: 'OK/NG' })];
  assert.equal(L.judgeLot(specs, { A: 1.5, B: 1.5, C: 'OK' }).verdict, 'pass');
  assert.equal(L.judgeLot(specs, { A: 1.5, B: 2.5, C: 'OK' }).verdict, 'fail');
  assert.equal(L.judgeLot(specs, { A: 2.5, B: '', C: 'OK' }).verdict, 'fail');     // 빈 칸이 있어도 벗어난 것이 있으면 불합격
  assert.equal(L.judgeLot(specs, { A: 1.5, B: '', C: 'OK' }).verdict, 'hold');
  assert.equal(L.judgeLot(specs, { A: 1.5, B: '', C: 'OK' }, { blankAs: 'ignore' }).verdict, 'pass');
  assert.equal(L.judgeLot(specs, {}, { blankAs: 'ignore' }).verdict, 'hold');       // 모두 비면 무시 설정이어도 보류
  assert.equal(L.judgeLot(specs, { A: '1.?', B: 1.5, C: 'OK' }).verdict, 'hold');
  assert.equal(L.judgeLot(specs, { ' a ': 1.5, b: 1.5, c: 'ok' }).verdict, 'pass'); // 항목 이름 띄어쓰기 · 대소문자
  assert.equal(L.judgeLot([], { A: 1 }).verdict, 'nospec');
});

console.log('예정 목록 ↔ 공유폴더 대조 (가상 샘플)');
const S0 = { nameRule: Sample.nameRule };
const rec0 = L.reconcile(Sample.plan, sampleFiles(), sampleReadings(), Sample.specs, S0);
const byLot = (rec, lot) => rec.rows.find(r => r.plan.lot === lot);
test('업로드 누락 · 중복 · 이름 어긋남 · 예정에 없는 파일을 찾음', () => {
  const d = Sample.planDetail;
  const missing = rec0.rows.filter(r => r.status === 'missing').map(r => r.plan.lot).sort();
  assert.deepEqual(missing, d.missing.concat([d.scanned]).sort());               // 스캔 이름 파일은 아직 짝을 못 지음
  assert.deepEqual(rec0.dupes.map(r => r.plan.lot), [d.dup]);
  assert.equal(rec0.badNames.length, 3);
  assert.deepEqual(rec0.extra.map(x => x.file.name).sort(), ['QP-1001_A2607-15_20260731.pdf', '스캔_20261015_001.pdf']);
  assert.ok(byLot(rec0, d.badname).file, '규칙과 다른 이름도 로트로 짝지음');
  assert.ok(byLot(rec0, d.badname).notes.some(n => /규칙과 달라/.test(n)));
});
test('스캔 이름 파일 — 판독하며 로트를 적으면 예정 목록과 짝이 맞음', () => {
  const files = sampleFiles(), rd = sampleReadings();
  const scan = files.find(f => /^스캔_/.test(f.name));
  rd[scan.id] = { values: Sample.truth[scan.name], lot: Sample.planDetail.scanned, at: '2026-10-16 10:00' };
  const rec = L.reconcile(Sample.plan, files, rd, Sample.specs, S0);
  assert.equal(byLot(rec, Sample.planDetail.scanned).status, 'pass');
  assert.equal(rec.counts.missing, 3);
  assert.equal(rec.counts.extra, 1);
});
test('8 · 9월 판독값의 판정 — 심어 둔 불합격 4건 · 보류 2건을 찾고, 경계값 8.10 은 합격', () => {
  const fails = rec0.rows.filter(r => r.status === 'fail').map(r => r.plan.lot + ':' + r.judge.fails.map(x => x.item).join('+')).sort();
  assert.deepEqual(fails, ['A2608-06:축 지름', 'A2609-03:외관', 'A2609-04:외경', 'A2609-13:외경']);
  const holds = rec0.rows.filter(r => r.status === 'hold').map(r => r.plan.lot).sort();
  assert.deepEqual(holds, ['A2608-09', 'A2609-05']);
  const edge = rec0.rows.find(r => r.reading && r.reading.values['구멍 지름'] === '8.10');
  assert.equal(edge.status, 'pass');
  assert.ok(edge.judge.items.find(x => x.item === '구멍 지름').near);
  const unit = byLot(rec0, 'A2609-04').judge.fails[0];
  assert.equal(unit.value, 52.06);
  // 10월은 아직 판독 전
  assert.ok(rec0.rows.filter(r => r.plan.date >= '2026-10').every(r => r.status === 'wait' || r.status === 'missing'));
});
test('10월 검사표를 정답대로 옮기면 10월 불합격 2건이 드러남', () => {
  const files = sampleFiles(), rd = sampleReadings();
  files.forEach(f => { if (!rd[f.id]) rd[f.id] = { values: Sample.truth[f.name], at: '2026-10-17 09:00', lot: /^스캔_/.test(f.name) ? Sample.planDetail.scanned : '' }; });
  const rec = L.reconcile(Sample.plan, files, rd, Sample.specs, S0);
  const oct = rec.rows.filter(r => r.plan.date >= '2026-10' && r.status === 'fail').map(r => r.plan.lot + ':' + r.judge.fails[0].item).sort();
  assert.deepEqual(oct, ['A2610-02:구멍 지름', 'A2610-03:외경']);
});
test('불합격 리스트 · 검사 누락 리스트 · 월별 요약의 숫자가 서로 맞음', () => {
  const fl = L.failList(rec0);
  assert.equal(new Set(fl.map(x => x.lot)).size, rec0.counts.fail);
  const ml = L.missingList(rec0);
  assert.equal(ml.filter(x => x.type === '업로드 누락').length, rec0.counts.missing);
  assert.equal(ml.filter(x => x.type === '판독 대기').length, rec0.counts.wait);
  assert.deepEqual(ml.filter(x => x.type === '검사 항목 누락').map(x => x.lot), ['A2608-09']);
  assert.ok(ml.find(x => x.type === '판독 확인 필요').detail.includes('25?.3'));
  const mon = L.monthly(rec0);
  assert.deepEqual(mon.map(m => m.month), ['2026-08', '2026-09', '2026-10']);
  assert.equal(mon.reduce((a, m) => a + m.plan, 0), Sample.plan.length);
  assert.equal(mon.reduce((a, m) => a + m.fail, 0), rec0.counts.fail);
  const sep = mon.find(m => m.month === '2026-09');
  assert.equal(sep.failRate, sep.fail / sep.judged);
  assert.equal(L.byItem(rec0)[0].fail >= 1, true);
});
test('「품번+날짜로 짝」 설정 — 로트 없이도 대조', () => {
  const plan = [{ date: '2026-09-09', part: 'QP-2040', lot: '' }];
  const files = [{ id: 'x', name: 'QP-2040_A2609-04_20260909.pdf' }];
  const rec = L.reconcile(plan, files, {}, Sample.specs, { nameRule: Sample.nameRule, matchBy: 'partDate' });
  assert.equal(rec.rows[0].status, 'wait');
});

test('옮기는 중(done:false)인 기록은 판정하지 않고 「판독 대기」로 둠', () => {
  const files = sampleFiles(), rd = sampleReadings();
  const f = files.find(x => x.name.startsWith('QP-2040_A2610-03'));
  rd[f.id] = { values: { 외경: '52.071' }, done: false };
  assert.equal(byLot(L.reconcile(Sample.plan, files, rd, Sample.specs, S0), 'A2610-03').status, 'wait');
  rd[f.id].done = true;
  assert.equal(byLot(L.reconcile(Sample.plan, files, rd, Sample.specs, S0), 'A2610-03').status, 'fail');
});

console.log('AI 판독 (반자동)');
const specs2040 = L.specsFor(Sample.specs, 'QP-2040');
test('판독 프롬프트 — 항목 · 단위만 넣고 품번은 넣지 않음, 개인정보는 읽지 말라고 함', () => {
  const p = L.buildReadPrompt(specs2040);
  ['외경', '내경', '높이', '무게', '외관', 'g', 'OK 또는 NG'].forEach(w => assert.ok(p.includes(w), w));
  assert.ok(!/QP-/.test(p));
  assert.ok(/서명/.test(p) && /JSON/.test(p));
});
test('AI 답 읽기 — 코드 묶음 · 끝 쉼표 · 띄어쓰기 다른 항목 이름 · 모르는 항목 · 빠진 항목', () => {
  const ans = '읽은 결과입니다.\n```json\n{ "로트": "A2610-07", "검사일": "2026.10.15", "값": { "외 경": "52.012", "내경": "40.021", "높이": "35.0?", "무게": "", "비고": "x", }, "확신낮음": ["높이"] }\n```';
  const r = L.parseAiReading(ans, specs2040);
  assert.equal(r.ok, true);
  assert.equal(r.values['외경'], '52.012');
  assert.equal(r.values['무게'], '');
  assert.deepEqual(r.unknown, ['비고']);
  assert.deepEqual(r.missing, ['외관']);
  assert.deepEqual(r.lowConf, ['높이']);
  assert.deepEqual([r.lot, r.date], ['A2610-07', '2026-10-15']);
  assert.equal(L.judgeLot(specs2040, r.values).verdict, 'hold');
  assert.equal(L.parseAiReading('죄송합니다, 읽을 수 없습니다.', specs2040).ok, false);
});
test('요약 프롬프트 — 품번을 「제품1」로 가리고, 답의 별칭을 원래 이름으로 되돌림', () => {
  const s = L.buildSummaryPrompt(rec0, { mask: true });
  assert.ok(!/QP-\d/.test(s.text), '품번이 남아 있음');
  assert.ok(s.text.includes('제품1'));
  assert.ok(s.text.includes('불합격 ' + rec0.counts.fail));
  assert.equal(L.unmask('제품2 외경이 상한 위', s.map), 'QP-2040 외경이 상한 위');
  assert.ok(/QP-2040/.test(L.buildSummaryPrompt(rec0, { mask: false }).text));
});
test('그림을 함께 보내는 요청 — 이미지 칸이 든 messages 를 그대로 보냄', () => {
  const msgs = [{ role: 'user', content: [{ type: 'text', text: '읽어줘' }, { type: 'image_url', image_url: { url: 'data:image/png;base64,AAAA' } }] }];
  const req = E.buildChatRequest({ baseUrl: 'https://api.openai.com/v1/', model: 'm', apiKey: 'k' }, msgs, { maxTokens: 800 });
  const body = JSON.parse(req.init.body);
  assert.equal(req.url, 'https://api.openai.com/v1/chat/completions');
  assert.equal(body.messages[0].content[1].image_url.url.slice(0, 10), 'data:image');
  assert.equal(body.max_tokens, 800);
  assert.equal(E.STORE_KEY, 'data10-13.ai');
});

console.log('샘플 · 저장');
test('샘플 PDF 32개 — base64 가 PDF 이고 크기가 목록과 같음, 글자 층에 측정값이 없음(손글씨 = 획)', () => {
  assert.equal(Sample.files.length, 32);
  Sample.files.forEach(f => {
    const b = Buffer.from(Pdfs[f.name], 'base64');
    assert.equal(b.slice(0, 5).toString(), '%PDF-', f.name);
    assert.equal(b.length, f.size, f.name);
    assert.deepEqual(readFileSync(new URL('../samples/공유폴더_샘플/' + f.name, import.meta.url)), b, f.name);
  });
  // 손글씨 값이 PDF 안에 글자로 들어 있지 않음(들어 있으면 「수기」 샘플이 아님)
  const one = Sample.files.find(f => f.name.startsWith('QP-2040_A2609-04'));
  const raw = Buffer.from(Pdfs[one.name], 'base64').toString('latin1');
  assert.ok(!raw.includes('52.06') && !raw.includes('A2609-04'));
});
test('저장 데이터 되살리기 — 이상한 값은 버리고 설정은 기본값으로', () => {
  const d = L.restoreDb({ plan: [{ part: 'A' }, null], files: [{ id: '1', name: 'a.pdf' }, { name: 'x' }], settings: { nearPct: 99, inclusive: false }, masks: [{ x: 0.1, y: 0.1, w: 0.2, h: 0.1 }, { x: 'a' }] });
  assert.equal(d.plan.length, 1); assert.equal(d.files.length, 1); assert.equal(d.masks.length, 1);
  assert.equal(d.settings.nearPct, 10); assert.equal(d.settings.inclusive, false);
  assert.deepEqual(L.restoreDb('x'), L.emptyDb());
});
test('리포에 회사 · 지명 낱말 없음(샘플 · 코드)', () => {
  // 낱말을 리포에 그대로 두지 않으려고 글자 번호로 적습니다
  const banned = [[0xac74, 0xd654], [0xcc3d, 0xc6d0], [0xd604, 0xb300], [0xb450, 0xc0b0], [0xd55c, 0xc6b8]].map(a => String.fromCharCode(...a));
  const txt = readFileSync(new URL('../js/sample-data.js', import.meta.url), 'utf8') + readFileSync(new URL('../js/logic.js', import.meta.url), 'utf8');
  banned.forEach(w => assert.ok(!txt.includes(w), w));
});

const { versions } = await import('../scripts/bump-version.mjs');
test('판 맞추기 — index.html ?v= · logic.js · app.js 가 같은 판 (scripts/bump-version.mjs)', () => {
  const v = versions();
  assert.equal(v.logic, L.VERSION, 'logic.js VERSION'); assert.equal(v.app, L.VERSION, 'app.js APP_VERSION');
  assert.ok(v.html.length >= 8 && v.html.every(x => x === L.VERSION), 'index.html 의 모든 js·css 에 ?v=' + L.VERSION + ' — ' + JSON.stringify(v.html));
});

console.log('\n' + passed + '개 통과' + (process.exitCode ? ' — 실패 있음' : ''));
