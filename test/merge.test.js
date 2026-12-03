// Logic test for merge-sheets.gs with mocked Google services (not a live Apps Script run).
// Run: node test/merge.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');

function tab(name, rows) {
  let data = rows.map((r) => r.slice());
  return {
    getName: () => name,
    get data() { return data; },
    getDataRange: () => ({ getValues: () => data.map((r) => r.slice()) }),
    clearContents: () => { data = []; },
    getRange: (r, c, nr, nc) => ({ setValues: (v) => { assert.strictEqual(v.length, nr); v.forEach((row, i) => { assert.strictEqual(row.length, nc); data[r - 1 + i] = row.slice(); }); } }),
  };
}
function makeEnv(tabs, patch = (c) => c) {
  const sheets = tabs.map(([n, rows]) => tab(n, rows));
  const triggers = [];
  const ss = { getSheets: () => sheets.slice(), getSheetByName: (n) => sheets.find((s) => s.getName() === n) || null, insertSheet: (n) => { const t = tab(n, []); sheets.push(t); return t; } };
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => { const t = { fn, getHandlerFunction: () => fn }; const b = { timeBased: () => b, everyDays: (n) => { t.days = n; return b; }, atHour: (h) => { t.hour = h; return b; }, inTimezone: (z) => { t.tz = z; return b; }, create: () => triggers.push(t) }; return b; },
    },
    Array, Math, String, Error,
  };
  vm.createContext(ctx);
  vm.runInContext(patch(fs.readFileSync(path.join(__dirname, '../_includes/code/merge-sheets.gs'), 'utf8')), ctx);
  return { ctx, ss, triggers, get: (n) => ss.getSheetByName(n).data };
}
const same = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b));
let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }

const D = new Date('2026-12-01T00:00:00+09:00');
test('지점_ 탭만 모으고 출처 열을 붙임, 다른 탭은 그대로', () => {
  const e = makeEnv([['지점_강남', [['날짜', '품목', '수량', '금액'], [D, '원두', 2, 24000], [D, '드립백', 10, 15000]]],
    ['지점_홍대', [['날짜', '품목', '수량', '금액'], [D, '원두', 1, 12000]]], ['메모', [['아무거나']]]]);
  const r = e.ctx.mergeSheets();
  assert.strictEqual(r.tabs, 2); assert.strictEqual(r.rows, 3);
  same(e.get('전체')[0], ['출처', '날짜', '품목', '수량', '금액']);
  assert.strictEqual(e.get('전체')[3][0], '지점_홍대');
  assert.ok(e.get('전체')[1][1] instanceof Date || typeof e.get('전체')[1][1].getTime === 'function');
  same(e.get('메모'), [['아무거나']]);
});
test('전체합계: 탭별 줄 수·수량·금액과 맨 아래 전체', () => {
  const e = makeEnv([['지점_강남', [['품목', '수량', '금액'], ['원두', 2, 24000], ['드립백', 10, 15000]]], ['지점_홍대', [['품목', '수량', '금액'], ['원두', 1, 12000]]]]);
  e.ctx.mergeSheets();
  same(e.get('전체합계'), [['탭', '줄 수', '수량', '금액'], ['지점_강남', 2, 12, 39000], ['지점_홍대', 1, 1, 12000], ['전체', 3, 13, 51000]]);
});
test('열 순서가 달라도 열 이름으로 맞추고, 없는 열은 빈칸', () => {
  const e = makeEnv([['지점_A', [['품목', '수량'], ['원두', 3]]], ['지점_B', [['수량', '품목', '비고'], [4, '시럽', '급함']]]]);
  e.ctx.mergeSheets();
  same(e.get('전체'), [['출처', '품목', '수량', '비고'], ['지점_A', '원두', 3, ''], ['지점_B', '시럽', 4, '급함']]);
});
test('빈 줄은 건너뛰고, "12,000원" 같은 글자 숫자도 더함', () => {
  const e = makeEnv([['지점_A', [['품목', '수량', '금액'], ['원두', '2개', '12,000원'], ['', '', ''], ['시럽', 1, 5000]]]]);
  const r = e.ctx.mergeSheets();
  assert.strictEqual(r.rows, 2); same(r.grand, ['전체', 2, 3, 17000]);
});
test('두 번 돌려도 전체 탭이 쌓이지 않음(새로 씀)', () => {
  const e = makeEnv([['지점_A', [['품목', '수량'], ['원두', 1], ['시럽', 2]]]]);
  e.ctx.mergeSheets(); e.ctx.mergeSheets();
  assert.strictEqual(e.get('전체').length, 3);
});
test('지점 탭이 줄어들면 이전 결과가 남지 않음', () => {
  const e = makeEnv([['지점_A', [['품목', '수량'], ['원두', 1], ['시럽', 2], ['컵', 3]]]]);
  e.ctx.mergeSheets();
  e.ss.getSheetByName('지점_A').clearContents(); e.ss.getSheetByName('지점_A').getRange(1, 1, 2, 2).setValues([['품목', '수량'], ['원두', 1]]);
  e.ctx.mergeSheets();
  same(e.get('전체'), [['출처', '품목', '수량'], ['지점_A', '원두', 1]]);
});
test('결과 탭 이름이 접두어로 시작해도 다시 모으지 않음', () => {
  const e = makeEnv([['지점_A', [['품목', '수량'], ['원두', 1]]]], (c) => c.replace("mergedSheet: '전체'", "mergedSheet: '지점_전체'"));
  e.ctx.mergeSheets(); e.ctx.mergeSheets();
  same(e.get('지점_전체'), [['출처', '품목', '수량'], ['지점_A', '원두', 1]]);
});
test('지점 탭이 하나도 없으면 알려 줌', () => {
  const e = makeEnv([['메모', [['x']]]]);
  assert.throws(() => e.ctx.mergeSheets(), /'지점_'로 시작하는 탭이 없어요/);
});
test('setupMergeTrigger: 여러 번 눌러도 매일 7시(서울) 하나', () => {
  const e = makeEnv([['지점_A', [['품목'], ['원두']]]]);
  e.ctx.setupMergeTrigger(); e.ctx.setupMergeTrigger();
  same(e.triggers.map((t) => [t.fn, t.days, t.hour, t.tz]), [['mergeSheets', 1, 7, 'Asia/Seoul']]);
});
test('다른 레시피 코드와 함수·상수 이름이 겹치지 않음', () => {
  const dir = path.join(__dirname, '../_includes/code');
  const names = (f) => [...fs.readFileSync(path.join(dir, f), 'utf8').matchAll(/^(?:function|const)\s+([A-Za-z_]+)/gm)].map((m) => m[1]);
  const mine = new Set(names('merge-sheets.gs'));
  for (const f of fs.readdirSync(dir).filter((f) => f !== 'merge-sheets.gs')) for (const x of names(f)) assert.ok(!mine.has(x), `${x} also in ${f}`);
});
console.log(`${n} tests passed`);
