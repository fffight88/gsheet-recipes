// Logic test for booking-monthly-status.gs with mocked Google services (not a live Apps Script run).
// Run: node test/monthly.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

function outTab() {
  let data = [];
  return { get data() { return data; }, clearContents: () => { data = []; }, widths: {}, formats: [], setColumnWidth(col, w) { this.widths[col] = w; },
    getRange(r, c, nr, nc) { const tab = this; return { setNumberFormat: (f) => { tab.formats.push([r, c, nr, nc, f]); }, setValues: (v) => { assert.strictEqual(v.length, nr); v.forEach((row) => assert.strictEqual(row.length, nc)); data = v.map((x) => x.slice()); } }; } };
}
function makeEnv({ now = '2026-12-05T00:30:00Z', also = [] } = {}) {
  const sheets = {};
  const triggers = [];
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = outTab()) };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } }
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    Utilities: { formatDate: (d, tz, f) => { const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).formatToParts(d).map((x) => [x.type, x.value])); return f.replace('yyyy', p.year).replace('MM', p.month).replace('dd', p.day).replace('HH', p.hour).replace('mm', p.minute); } },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => { const t = { fn, getHandlerFunction: () => fn }; const b = { timeBased: () => b, everyDays: (n) => { t.days = n; return b; }, atHour: (h) => { t.hour = h; return b; }, inTimezone: (z) => { t.tz = z; return b; }, create: () => triggers.push(t) }; return b; },
    },
    MailApp: {}, CalendarApp: {}, Date: FakeDate, Intl,
  };
  vm.createContext(ctx);
  for (const f of also) vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/' + f), 'utf8'), ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../_includes/code/booking-monthly-status.gs'), 'utf8'), ctx);
  const sh = (sheets['예약목록'] = makeSheet());
  sh.appendRow(['접수 시각', '이름', '연락처', '이메일', '날짜', '시간', '인원', '상태']);
  const add = (date, time, people, status) => sh.appendRow(['접수', '손님', '010', 'g@example.com', date, time, people, status]);
  return { ctx, sheets, triggers, add, out: () => sheets['월별현황'].data };
}
let n = 0;
function test(name, fn) { fn(); n++; console.log('ok -', name); }
const same = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b));

test('달마다 확정·대기·취소·확정 인원·취소 비율', () => {
  const e = makeEnv();
  e.add('2026-11-20', '14:00', 2, '확정'); e.add('2026-11-21', '14:00', 3, '확정'); e.add('2026-11-21', '14:00', 1, '취소'); e.add('2026-11-22', '10:00', 4, '대기');
  e.add('2026-12-06', '10:00', 2, '확정');
  assert.strictEqual(e.ctx.updateMonthlyStatus(), 2);
  same(e.out().slice(0, 3), [['월', '확정', '확정 인원', '대기', '취소', '취소 비율'], ['2026-11', 2, 5, 1, 1, '25%'], ['2026-12', 1, 2, 0, 0, '0%']]);
});
test('시트가 날짜·시간을 날짜 값으로 바꿔도("2026. 12. 6", "9:00") 읽음, 달 순서대로', () => {
  const e = makeEnv();
  e.add('2026. 12. 6', '9:00', 2, '확정'); e.add('2026-10-02', '9:00', 1, '확정');
  e.ctx.updateMonthlyStatus();
  same(e.out().slice(1, 3).map((r) => r[0]), ['2026-10', '2026-12']);
  assert.ok(e.out().some((r) => r[0] === '09:00' && r[1] === 1));
});
test('이번 달(서울 기준) 시간대별 확정만 세고, 다른 달·대기는 빼기', () => {
  const e = makeEnv({ now: '2026-11-30T16:00:00Z' }); // 서울은 12/1 01:00
  e.add('2026-12-03', '14:00', 2, '확정'); e.add('2026-12-04', '14:00', 2, '확정'); e.add('2026-12-04', '10:00', 1, '대기'); e.add('2026-11-30', '10:00', 1, '확정');
  e.ctx.updateMonthlyStatus();
  const i = e.out().findIndex((r) => r[0] === '2026-12 시간대별 확정');
  assert.ok(i > 0);
  same(e.out()[i + 1], ['14:00', 2, '', '', '', '']);
  assert.ok(!e.out().slice(i + 1).some((r) => r[0] === '10:00'));
});
test('이번 달 확정이 없으면 (아직 없음)', () => {
  const e = makeEnv(); e.add('2026-11-01', '10:00', 1, '확정');
  e.ctx.updateMonthlyStatus();
  assert.ok(e.out().some((r) => r[0] === '(아직 없음)'));
});
test('날짜를 못 읽는 줄·빈 상태·다른 상태는 세지 않음, 인원 "3명"도 읽음', () => {
  const e = makeEnv();
  e.add('미정', '10:00', 1, '확정'); e.add('2026-12-10', '10:00', 1, ''); e.add('2026-12-10', '10:00', 1, '보류'); e.add('2026-12-10', '10:00', '3명', '확정');
  e.ctx.updateMonthlyStatus();
  same(e.out()[1], ['2026-12', 1, 3, 0, 0, '0%']);
});
test('두 번 돌려도 같은 결과(새로 씀)', () => {
  const e = makeEnv(); e.add('2026-12-10', '10:00', 1, '확정');
  e.ctx.updateMonthlyStatus(); const a = JSON.stringify(e.out()); e.ctx.updateMonthlyStatus();
  assert.strictEqual(JSON.stringify(e.out()), a);
});
test('예약목록 탭이 없으면 알려 줌', () => {
  const e = makeEnv(); delete e.sheets['예약목록'];
  assert.throws(() => e.ctx.updateMonthlyStatus(), /'예약목록' 탭이 없어요/);
});
test('setupMonthlyStatusTrigger: 여러 번 눌러도 매일 6시(서울) 하나', () => {
  const e = makeEnv(); e.ctx.setupMonthlyStatusTrigger(); e.ctx.setupMonthlyStatusTrigger();
  same(e.triggers.map((t) => [t.fn, t.days, t.hour, t.tz]), [['updateMonthlyStatus', 1, 6, 'Asia/Seoul']]);
});
test('예약 1편·전날 알림 코드와 한 프로젝트에 같이 들어가도 이름 충돌 없음', () => {
  const e = makeEnv({ also: ['booking-auto-confirm.gs', 'pass-deduct.gs', 'booking-reminder.gs'] });
  e.add('2026-12-10', '10:00', 1, '확정');
  assert.strictEqual(e.ctx.updateMonthlyStatus(), 1);
  const dir = path.join(__dirname, '../_includes/code');
  const names = (f) => [...fs.readFileSync(path.join(dir, f), 'utf8').matchAll(/^(?:function|const)\s+([A-Za-z_]+)/gm)].map((m) => m[1]);
  const mine = new Set(names('booking-monthly-status.gs'));
  for (const f of fs.readdirSync(dir).filter((f) => f !== 'booking-monthly-status.gs')) for (const x of names(f)) assert.ok(!mine.has(x), `${x} also in ${f}`);
});
test("확정 줄의 인원 칸을 읽지 못하면('2~3명', '1.5') 숫자를 이어 붙여 세지 않고 0으로 두며, 표 아래에 몇 건인지 적음", () => {
  const e = makeEnv();
  e.add('2026-12-10', '10:00', 2, '확정'); e.add('2026-12-10', '10:00', '2~3명', '확정'); e.add('2026-12-11', '10:00', '1.5', '확정'); e.add('2026-12-11', '10:00', '', '확정');
  e.ctx.updateMonthlyStatus();
  same(e.out()[1], ['2026-12', 4, 2, 0, 0, '0%']);                               // 예전에는 확정 인원 2 + 23 + 15 = 40 (빈칸은 예전처럼 0)
  same(e.out()[e.out().length - 1], ["인원 칸을 읽지 못한 확정 예약 2건은 확정 인원에 넣지 않았어요 (예: '2~3명')", '', '', '', '', '']);
  assert.ok(e.out()[e.out().length - 2][0].startsWith('새로 쓴 시각: '));
});
test("1편이 '확인 필요'로 적은 줄은 확정·대기·취소 어디에도 세지 않고, 읽지 못한 줄이 없으면 표 아래에 덧붙는 줄도 없음", () => {
  const e = makeEnv();
  e.add('2026-12-10', '10:00', 2, '확정'); e.add('2026-12-10', '10:00', '2~3명', '확인 필요'); e.add('2026-12-10', '10:00', '두 명', '대기');
  e.ctx.updateMonthlyStatus();
  same(e.out()[1], ['2026-12', 1, 2, 1, 0, '0%']);
  assert.ok(e.out()[e.out().length - 1][0].startsWith('새로 쓴 시각: '));
});
// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
test("보안 F1: 시간 칸에 적힌 글이 HH:MM이 아니면(수식처럼 생긴 글 포함) 월별현황에 앞에 '를 붙여 글자로 적고, 평범한 시간은 예전 그대로", () => {
  const e = makeEnv();
  e.add('2026-12-06', "'=IMPORTDATA(\"https://example.net\")", 1, '확정'); e.add('2026-12-06', "'오전반", 2, '확정'); e.add('2026-12-07', '9:00', 2, '확정');
  e.ctx.updateMonthlyStatus();
  const a = e.out().map((r) => r[0]);
  assert.ok(a.includes("'=IMPORTDATA(\"https://example.net\")") && a.includes("'오전반") && a.includes('09:00'), JSON.stringify(a));
  assert.ok(!a.some((c) => typeof c === 'string' && /^[=+\-@]/.test(c)), JSON.stringify(a));
});

console.log(`${n} tests passed`);
