// 헤드리스 브라우저로 주요 흐름 점검 (선택 — playwright-core 가 있는 PC 에서만)
//   PLAYWRIGHT_CORE=/경로/node_modules/playwright-core node scripts/check-browser.mjs
// file:// 로 index.html 을 열어: 처음 열면 샘플 → ① 업로드 점검 숫자 → ② 판독(검사표 그림 · 가상 AI 답 → 칸 채우기 → 판독 완료)
// → 가릴 영역 그리기 · 가린 그림 받기 → ③ 합불 결과 엑셀 내려받아 다시 읽기 → ④ 프롬프트에 품번 없음
// → 모든 자료 지우기 → 샘플 엑셀 · PDF 를 파일 고르기로 넣기 → 폭별 가로 넘침. JS 오류가 하나라도 있으면 실패.
// BREAK=1 이면 일부러 넓은 상자를 넣어 넘침 점검기가 잡는지 봅니다.
import { createRequire } from 'node:module';
import path from 'node:path';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
const require = createRequire(import.meta.url);
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const { chromium } = require(process.env.PLAYWRIGHT_CORE || 'playwright-core');
const XLSX = require(path.join(root, 'vendor/xlsx.full.min.js'));
const url = 'file://' + path.join(root, 'index.html');
const shots = process.env.SHOTS;

const errors = [], problems = [];
const browser = await chromium.launch();
const ctx = await browser.newContext({ acceptDownloads: true, viewport: { width: 1440, height: 1000 } });
const page = await ctx.newPage();
page.on('pageerror', e => errors.push('pageerror: ' + e.message));
page.on('console', m => { if (m.type() === 'error') errors.push('console: ' + m.text()); });
page.on('dialog', d => d.accept());
function ok(cond, msg) { if (!cond) { problems.push(msg); console.log('  FAIL ' + msg); } else console.log('  ok  ' + msg); }
async function go(hash) { await page.evaluate(h => { location.hash = h; }, hash); await page.waitForTimeout(300); }
async function click(sel, text) { await page.locator(sel, text ? { hasText: text } : undefined).first().click(); await page.waitForTimeout(300); }
async function shot(name) { if (shots) await page.screenshot({ path: path.join(shots, name + '.png') }); }
async function dl(fn) {
  const [d] = await Promise.all([page.waitForEvent('download'), fn()]);
  const f = path.join(root, '.check-' + Date.now() + path.extname(d.suggestedFilename()));
  await d.saveAs(f); const b = fs.readFileSync(f); fs.unlinkSync(f);
  return { name: d.suggestedFilename(), bytes: b };
}
const db = () => page.evaluate(() => JSON.parse(localStorage.getItem('data10-13.db')));
const tileText = () => page.evaluate(() => [...document.querySelectorAll('.tile')].map(t => t.innerText.replace(/\s+/g, ' ')));

await page.goto(url);
await page.waitForTimeout(600);
let d = await db();
ok(d && d.sample && d.plan.length === 33 && d.files.length === 32, '처음 열면 가상 샘플(예정 33 · PDF 32)이 들어감');
ok(page.url().endsWith('#/check'), '샘플을 넣으면 ① 업로드 점검으로');
const tiles = await tileText();
ok(tiles.some(t => /업로드 누락 4로트/.test(t)), '업로드 누락 4로트(스캔 이름 파일 포함) — ' + tiles[1]);
ok(tiles.some(t => /중복 · 이름 어긋남 1 · 3/.test(t)), '중복 1 · 이름 어긋남 3');
await shot('check');

// ② 판독
await go('#/read');
await page.waitForSelector('.page-wrap canvas', { timeout: 20000 });
const cw = await page.evaluate(() => { const c = document.querySelector('.page-wrap canvas'); return [c.width, c.height]; });
ok(cw[0] > 300 && cw[1] > cw[0], '검사표 그림을 그림(' + cw.join('×') + ')');
const first = await page.evaluate(() => document.querySelector('.read-bar select').selectedOptions[0].textContent);
ok(/판독 대기/.test(first), '「판독 대기 · 보류」 거름에서 판독 대기 파일부터 — ' + first);
await click('summary', 'AI 로 읽기');
await click('button', '가상 AI 답 예시 넣기');
await click('button', '답 읽어 칸 채우기');
const vals = await page.evaluate(() => [...document.querySelectorAll('.item-row input')].map(i => i.value));
ok(vals.length >= 4 && vals.every(v => v !== ''), 'AI 답으로 칸이 채워짐 — ' + vals.join(', '));
ok(await page.locator('.item-row.low').count() === 1, '확신 낮은 칸 하나가 노랗게');
const verdict = await page.locator('.verdict').innerText();
ok(/판정/.test(verdict), '바로 판정이 보임 — ' + verdict.replace(/\s+/g, ' '));
await shot('read');
const fname = await page.evaluate(() => document.querySelector('.read-bar select').selectedOptions[0].textContent.replace(/^\[[^\]]+\]\s*/, ''));
await click('button', '판독 완료 · 다음');
d = await db();
const doneOne = Object.values(d.readings).filter(r => r.done === true);
ok(doneOne.length === 1 && /AI/.test(doneOne[0].by), '판독 완료가 저장됨(AI 읽기 + 사람 확인) — ' + fname);
const next = await page.evaluate(() => document.querySelector('.read-bar select').selectedOptions[0].textContent);
ok(!next.includes(fname), '다음 판독 대기 파일로 넘어감 — ' + next);

// 손으로 옮기기 + Enter
await page.waitForSelector('.page-wrap canvas', { timeout: 20000 });
const inputs = page.locator('.item-row input');
const n = await inputs.count();
for (let i = 0; i < n; i++) { await inputs.nth(i).fill(i === 0 ? '999' : ''); }
await page.waitForTimeout(100);
ok(/불합격/.test(await page.locator('.verdict').innerText()), '벗어난 값을 적으면 바로 「불합격」');

// 가릴 영역
const masks0 = (await db()).masks.length;
await click('button', '가릴 영역 그리기');
const box = await page.locator('.mask-layer').boundingBox();
await page.mouse.move(box.x + box.width * 0.1, box.y + box.height * 0.1);
await page.mouse.down();
await page.mouse.move(box.x + box.width * 0.3, box.y + box.height * 0.15, { steps: 5 });
await page.mouse.up();
await page.waitForTimeout(300);
ok((await db()).masks.length === masks0 + 1, '끌어서 가릴 영역을 더함');
await page.waitForSelector('.page-wrap canvas', { timeout: 20000 });
await click('summary', 'AI 로 읽기');
const img = await dl(() => page.locator('button', { hasText: '그림 받기' }).first().click());
ok(img.bytes.length > 20000 && img.bytes[0] === 0xff && img.bytes[1] === 0xd8, '가린 그림을 JPG 로 받음 — ' + img.name + ' ' + Math.round(img.bytes.length / 1024) + 'KB');

// ③ 합불 결과
await go('#/result');
const x = await dl(() => page.locator('button', { hasText: '엑셀로 내려받기' }).first().click());
const wb = XLSX.read(x.bytes, { type: 'buffer' });
ok(['합불_전체', '불합격_리스트', '검사누락_리스트', '월별_요약', '판독값'].every(s => wb.SheetNames.includes(s)), '엑셀 시트 — ' + wb.SheetNames.join(', '));
const fails = XLSX.utils.sheet_to_json(wb.Sheets['불합격_리스트']);
ok(fails.length >= 4 && fails.some(r => r['로트'] === 'A2609-04' && r['벗어난 항목'] === '외경'), '불합격 리스트에 A2609-04 외경 등 ' + fails.length + '줄');
const miss = XLSX.utils.sheet_to_json(wb.Sheets['검사누락_리스트']);
ok(miss.filter(r => r['구분'] === '업로드 누락').length === 4, '검사 누락 리스트에 업로드 누락 4건');
const mon = XLSX.utils.sheet_to_json(wb.Sheets['월별_요약']);
ok(mon.length === 3 && mon.reduce((a, r) => a + r['예정'], 0) === 33, '월별 요약 3개월 · 예정 합 33');
await shot('result');

// ④ AI 요약
await go('#/ai');
const prompt = await page.locator('pre').first().innerText();
ok(!/QP-\d/.test(prompt) && /제품1/.test(prompt), '요약 프롬프트에 품번 없음(제품1 …)');

for (const hsh of ['#/spec', '#/settings', '#/import', '#/check']) { await go(hsh); }
ok(true, '⑤ · 설정 · 자료 넣기 화면 열림');

// 폭별 가로 넘침
async function overflow() {
  return page.evaluate(() => {
    const W = document.documentElement.clientWidth, bad = [];
    for (const el of document.querySelectorAll('body *')) {
      const r = el.getBoundingClientRect();
      if (!r.width || !r.height) continue;
      let p = el.parentElement, inner = false;
      while (p) { const ox = getComputedStyle(p).overflowX; if (ox === 'auto' || ox === 'scroll') { inner = true; break; } p = p.parentElement; }
      if (!inner && r.right > W + 1) bad.push(el.tagName.toLowerCase() + '.' + el.className + ' ' + Math.round(r.right) + '>' + W);
    }
    return bad.slice(0, 3);
  });
}
if (process.env.BREAK) await page.evaluate(() => { const b = document.createElement('div'); b.style.width = '2000px'; b.style.height = '5px'; b.id = 'brk'; document.body.appendChild(b); });
for (const w of [360, 390, 768, 1280]) {
  await page.setViewportSize({ width: w, height: 900 });
  for (const hsh of ['#/import', '#/check', '#/read', '#/result', '#/ai', '#/spec', '#/settings']) {
    await go(hsh);
    if (hsh === '#/read') await page.waitForSelector('.page-wrap canvas', { timeout: 20000 });
    if (process.env.BREAK && !(await page.$('#brk'))) await page.evaluate(() => { const b = document.createElement('div'); b.style.width = '2000px'; b.style.height = '5px'; b.id = 'brk'; document.body.appendChild(b); });
    const bad = await overflow();
    if (bad.length) problems.push(w + 'px ' + hsh + ' 가로 넘침: ' + bad.join(' | '));
  }
  console.log('  ..  ' + w + 'px 7화면 넘침 점검');
}
await page.setViewportSize({ width: 1440, height: 1000 });

// 모든 자료 지우기 → 파일 고르기로 샘플 넣기
await go('#/settings');
await click('button', '모든 자료 지우기');
d = await db();
ok(d.plan.length === 0 && d.files.length === 0 && d.cleared, '모든 자료 지움');
await page.reload(); await page.waitForTimeout(500);
ok((await db()).files.length === 0, '지운 뒤 다시 열어도 샘플이 저절로 들어오지 않음');
await go('#/import');
const fileInputs = page.locator('input[type=file]');
await fileInputs.nth(0).setInputFiles(path.join(root, 'samples/검사예정목록_샘플.xlsx'));
await page.waitForTimeout(500);
await click('button', '이 내용으로 바꾸기');
await fileInputs.nth(1).setInputFiles(path.join(root, 'samples/스펙기준표_샘플.xlsx'));
await page.waitForTimeout(500);
await click('button', '이 내용으로 바꾸기');
const pdfDir = path.join(root, 'samples/공유폴더_샘플');
const pdfs = fs.readdirSync(pdfDir).filter(f => f.endsWith('.pdf')).map(f => path.join(pdfDir, f));
await page.locator('input[type=file][multiple]').first().setInputFiles(pdfs);
await page.waitForTimeout(1500);
d = await db();
ok(d.plan.length === 33 && d.specs.length === 13 && d.files.length === 32 && !d.sample, '엑셀 2개 + PDF 32개를 파일 고르기로 넣음');
await page.locator('input[type=file][multiple]').first().setInputFiles(pdfs.slice(0, 2));
await page.waitForTimeout(800);
ok((await db()).files.length === 32, '같은 PDF 를 다시 넣으면 건너뜀');
await go('#/check');
ok((await tileText()).some(t => /업로드 누락 4로트/.test(t)), '내 파일로 넣어도 업로드 누락 4로트');
await go('#/read');
await page.waitForSelector('.page-wrap canvas', { timeout: 20000 });
ok(true, '넣은 PDF(IndexedDB)를 판독 화면에서 그림');

await browser.close();
if (errors.length) problems.push('JS 오류: ' + errors.slice(0, 5).join(' | '));
console.log(problems.length ? '\n실패 ' + problems.length + '건\n- ' + problems.join('\n- ') : '\n모두 통과');
process.exitCode = problems.length ? 1 : 0;
