// Logic test for sales-monthly-report.gs with mocked Google services (not a live Apps Script run).
// Run: node test/salesreport.test.js
const fs = require('fs');
const vm = require('vm');
const assert = require('assert');
const path = require('path');
const { makeSheet } = require('./sheetmock');

// now = 2026-12-01 08:30 KST (23:30Z the day before) → 지난달 = 2026-11, 전월 = 2026-10
function makeEnv({ now = '2026-11-30T23:30:00Z', quota = 100, header, owner = '', noLedger = false, patch = (c) => c } = {}) {
  const sheets = {};
  const mails = [];
  const triggers = [];
  let left = quota;
  const ss = { getSheetByName: (n) => sheets[n] || null, insertSheet: (n) => (sheets[n] = makeSheet()) };
  class FakeDate extends Date { constructor(...a) { if (a.length) super(...a); else super(now); } }
  const ctx = {
    SpreadsheetApp: { getActive: () => ss },
    MailApp: {
      sendEmail: (to, subject, body) => { left--; mails.push({ to, subject, body }); },
      getRemainingDailyQuota: () => left,
    },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }) },
    // 'yyyy-MM-dd' and 'yyyy-MM' only
    Utilities: { formatDate: (d, tz, f) => new Intl.DateTimeFormat('sv-SE', { timeZone: tz }).format(d).slice(0, f.length) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (t) => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: (fn) => {
        const t = { fn, getHandlerFunction: () => fn };
        const b = { timeBased: () => b, onMonthDay: (d) => { t.monthDay = d; return b; }, atHour: (h) => { t.hour = h; return b; }, inTimezone: (z) => { t.tz = z; return b; }, create: () => triggers.push(t) };
        return b;
      },
    },
    Date: FakeDate, Intl,
  };
  vm.createContext(ctx);
  let code = fs.readFileSync(path.join(__dirname, '../_includes/code/sales-monthly-report.gs'), 'utf8');
  if (owner) code = code.replace("ownerEmail: ''", `ownerEmail: '${owner}'`);
  vm.runInContext(patch(code), ctx);
  if (!noLedger) {
    const src = (sheets['매출장부'] = makeSheet());
    src.appendRow(header || ['날짜', '품목', '수량', '금액']);
  }
  // day is a KST date like '2026-11-03' (stored as a date value at KST midnight, like a typed date in a Seoul-timezone sheet),
  // or 'YYYY-MM-DD HH:mm' for a timestamp, or raw:true to store the given value as-is.
  const add = (day, item, amount, { raw = false } = {}) => {
    const d = raw ? day : new Date((day.length > 10 ? day.replace(' ', 'T') + ':00' : day + 'T00:00:00') + '+09:00');
    sheets['매출장부'].appendRow([d, item, 1, amount]);
  };
  return { ctx, sheets, mails, triggers, add };
}

let n = 0;
const same = (a, b) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b)); // arrays from the vm realm
function test(name, fn) { fn(); n++; console.log('ok -', name); }

test('지난달(KST) 매출만 모아 합계·건수·품목 순위를 메일 한 통으로 보내고 월별요약에 한 줄', () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-11-03', '원두 1kg', 30000); add('2026-11-03', '드립백', 15000); add('2026-11-21', '원두 1kg', 60000);
  add('2026-10-15', '원두 1kg', 70000); add('2026-12-01', '드립백', 99999); add('2026-09-30', '드립백', 88888);
  const r = ctx.reportLastMonth();
  assert.strictEqual(r.month, '2026-11'); assert.strictEqual(r.total, 105000); assert.strictEqual(r.count, 3);
  assert.strictEqual(mails.length, 1);
  assert.strictEqual(mails[0].subject, '[○○상회] 2026-11 매출 요약: 105,000원');
  const body = mails[0].body;
  assert.ok(body.includes('매출 합계 105,000원 · 3건 (한 건 평균 35,000원)'));
  assert.ok(body.includes('1. 원두 1kg: 90,000원 (85.7%)'));
  assert.ok(body.includes('2. 드립백: 15,000원 (14.3%)'));
  assert.ok(body.includes('가장 많이 판 날: 2026-11-21 (60,000원)'));
  const out = sheets['월별요약'].rows;
  same(out[0], ['월', '매출 합계', '건수', '전월 대비', '품목 순위', '메일']);
  same(out[1], ['2026-11', 105000, 3, '전월(2026-10)보다 35,000원 늘었어요 (+50%)', '원두 1kg 90,000원, 드립백 15,000원', '보냄']);
});
test('전월 대비: 줄었을 때, 같을 때, 전월 기록이 없을 때', () => {
  const a = makeEnv(); a.add('2026-11-10', '원두', 80000); a.add('2026-10-10', '원두', 100000);
  assert.strictEqual(a.ctx.reportLastMonth().compare, '전월(2026-10)보다 20,000원 줄었어요 (-20%)');
  const b = makeEnv(); b.add('2026-11-10', '원두', 50000); b.add('2026-10-10', '원두', 50000);
  assert.strictEqual(b.ctx.reportLastMonth().compare, '전월(2026-10)과 같아요.');
  const c = makeEnv(); c.add('2026-11-10', '원두', 50000);
  assert.strictEqual(c.ctx.reportLastMonth().compare, '전월(2026-10) 기록이 없어 비교하지 않았어요.');
  assert.ok(c.mails[0].body.includes('전월(2026-10) 기록이 없어 비교하지 않았어요.'));
});
test('전월 대비 비율은 소수 첫째 자리까지(+13.6%)', () => {
  const e = makeEnv(); e.add('2026-11-10', '원두', 1250000); e.add('2026-10-10', '원두', 1100000);
  assert.strictEqual(e.ctx.reportLastMonth().compare, '전월(2026-10)보다 150,000원 늘었어요 (+13.6%)');
});
test('1월 1일에 돌면 작년 12월을 정리하고 11월과 비교', () => {
  const e = makeEnv({ now: '2026-12-31T23:30:00Z' }); // 2027-01-01 08:30 KST
  e.add('2026-12-24', '케이크', 40000); e.add('2026-11-24', '케이크', 20000); e.add('2027-01-01', '케이크', 1);
  const r = e.ctx.reportLastMonth();
  assert.strictEqual(r.month, '2026-12'); assert.strictEqual(r.total, 40000);
  assert.strictEqual(r.compare, '전월(2026-11)보다 20,000원 늘었어요 (+100%)');
});
test('달 경계(KST): 11/30 23:50은 11월, 12/1 00:30(11/30 15:30Z)은 12월', () => {
  const e = makeEnv();
  e.add('2026-11-30 23:50', '원두', 1000); e.add('2026-12-01 00:30', '원두', 5000); e.add('2026-10-31 23:59', '원두', 300); e.add('2026-11-01 00:00', '원두', 20);
  const r = e.ctx.reportLastMonth();
  assert.strictEqual(r.total, 1020); assert.strictEqual(r.prevTotal, 300);
});
test('같은 달을 두 번 실행해도 메일은 한 번(월이 글자로 남아 비교됨)', () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-11-10', '원두', 1000);
  ctx.reportLastMonth();
  assert.strictEqual(ctx.reportLastMonth().skipped, true);
  assert.strictEqual(mails.length, 1); assert.strictEqual(sheets['월별요약'].rows.length, 2);
  assert.strictEqual(typeof sheets['월별요약'].rows[1][0], 'string');
});
test('금액 칸: "12,000원"→12000, 환불 -5000은 빼고, 빈칸·글자만 있는 줄은 세지 않음', () => {
  const e = makeEnv();
  e.add('2026-11-10', '원두', '12,000원'); e.add('2026-11-11', '원두', -5000); e.add('2026-11-12', '원두', ''); e.add('2026-11-13', '원두', '미정'); e.add('2026-11-14', '원두', 0);
  const r = e.ctx.reportLastMonth();
  assert.strictEqual(r.total, 7000); assert.strictEqual(r.count, 3);
});
test("salesNumber_: 숫자와 '숫자 + 짧은 단위'만 읽고, 글 속의 아무 숫자나 집지 않음(빈칸과 읽지 못한 칸은 null)", () => {
  const f = makeEnv().ctx.salesNumber_;
  const day = new Date('2026-12-09T00:00:00+09:00'); // 시트가 '12/9'를 날짜 값으로 바꿔 둔 칸
  const cases = [[12000, 12000], ['12,000원', 12000], ['1,200', 1200], ['1.5kg', 1.5], ['-5000', -5000], [-5000, -5000], [0, 0], ['', null], [null, null],
    ['#DIV/0!', null], ['#N/A', null], ['품절(12/9 입고)', null], [day, null], ['약 10개', null], ['３개', null], ['１２', null], ['미정', null], ['3~5', null], ['12/9', null], ['12,000원 (현금)', null]];
  same(cases.map(([v]) => f(v)), cases.map(([, want]) => want));
});
test("금액 칸의 오류 값·'품절(12/9 입고)'·날짜 값은 합계에서 빼고, 메일과 월별요약에 어느 줄인지 알림(빈칸과 전월 줄은 알리지 않음)", () => {
  const { ctx, sheets, mails, add } = makeEnv();
  add('2026-11-03', '원두', 30000); add('2026-11-04', '드립백', '품절(12/9 입고)'); add('2026-11-05', '원두', '#DIV/0!');
  add('2026-11-06', '', new Date('2026-12-09T00:00:00+09:00')); add('2026-11-07', '원두', ''); add('2026-10-10', '원두', '#N/A'); add('2026-10-11', '원두', 20000);
  const r = ctx.reportLastMonth();
  assert.strictEqual(r.total, 30000); assert.strictEqual(r.count, 1); assert.strictEqual(r.prevTotal, 20000); assert.strictEqual(r.unread, 3);
  const body = mails[0].body;
  assert.ok(body.includes("\n\n금액 칸을 숫자로 읽지 못해 합계에서 뺀 줄 3개 (장부에서 확인해 주세요)\n- 3번째 줄 드립백: '품절(12/9 입고)'\n- 4번째 줄 원두: '#DIV/0!'\n- 5번째 줄 (품목 칸 비어 있음): 날짜 값\n\n시트의 '월별요약' 탭에"), body);
  assert.strictEqual(sheets['월별요약'].rows[1][5], '보냄 (금액 확인 3줄)');
});
test('금액을 모두 읽은 달은 메일과 월별요약이 예전과 같은 모양, 읽은 줄이 하나도 없는 달에도 읽지 못한 줄은 알림', () => {
  const a = makeEnv(); a.add('2026-11-03', '원두', 30000);
  assert.strictEqual(a.ctx.reportLastMonth().unread, 0);
  assert.ok(!a.mails[0].body.includes('읽지 못해')); assert.strictEqual(a.sheets['월별요약'].rows[1][5], '보냄');
  const b = makeEnv(); b.add('2026-11-03', '원두', '미정');
  assert.strictEqual(b.ctx.reportLastMonth().count, 0);
  assert.ok(b.mails[0].body.includes("이 달에 적힌 매출이 없어요.") && b.mails[0].body.includes("- 2번째 줄 원두: '미정'"));
});
test('날짜가 글자여도 읽고("2026-11-03", "2026. 11. 3", "11/3/2026"), 못 읽는 날짜·빈 줄은 건너뜀', () => {
  const e = makeEnv();
  e.add('2026-11-03', '원두', 100, { raw: true }); e.add('2026. 11. 3', '원두', 200, { raw: true }); e.add('11/3/2026', '원두', 400, { raw: true });
  e.add('지난주', '원두', 9999, { raw: true }); e.add('', '', '', { raw: true });
  const r = e.ctx.reportLastMonth();
  assert.strictEqual(r.total, 700); assert.strictEqual(r.count, 3);
});
test('품목 칸이 비면 따로 묶고, topN을 넘는 품목은 "그 밖"으로 합침', () => {
  const e = makeEnv({ patch: (c) => c.replace('topN: 5', 'topN: 2') });
  e.add('2026-11-01', 'A', 500); e.add('2026-11-01', 'B', 400); e.add('2026-11-01', 'C', 300); e.add('2026-11-01', '', 200);
  e.ctx.reportLastMonth();
  const body = e.mails[0].body;
  assert.ok(body.includes('1. A: 500원') && body.includes('2. B: 400원'));
  assert.ok(!body.includes('3. C'));
  assert.ok(body.includes('그 밖 2개 품목: 500원'));
  assert.strictEqual(e.sheets['월별요약'].rows[1][4], 'A 500원, B 400원');
});
test('매출이 없는 달도 0원 메일을 보내고 기록함', () => {
  const { ctx, sheets, mails } = makeEnv();
  const r = ctx.reportLastMonth();
  assert.strictEqual(r.count, 0);
  assert.strictEqual(mails[0].subject, '[○○상회] 2026-11 매출 요약: 0원');
  assert.ok(mails[0].body.includes('이 달에 적힌 매출이 없어요.'));
  same(sheets['월별요약'].rows[1].slice(0, 3), ['2026-11', 0, 0]);
});
test('열 이름이 다르면 어떤 이름을 못 찾았는지 알려 줌', () => {
  const { ctx } = makeEnv({ header: ['날짜', '상품', '수량', '금액'] });
  assert.throws(() => ctx.reportLastMonth(), /열 이름을 찾지 못했어요: 품목/);
});
test('장부 탭 이름이 다르면 알려 줌', () => {
  const { ctx } = makeEnv({ noLedger: true });
  assert.throws(() => ctx.reportLastMonth(), /장부 탭을 찾지 못했어요: 매출장부/);
});
test('메일 한도가 0이면 기록하지 않고 멈춤(다시 실행하면 그때 보냄)', () => {
  const { ctx, sheets, mails, add } = makeEnv({ quota: 0 });
  add('2026-11-10', '원두', 1000);
  assert.throws(() => ctx.reportLastMonth(), /메일 수를 다 썼어요/);
  assert.strictEqual(mails.length, 0); assert.strictEqual(sheets['월별요약'].rows.length, 1);
});
test('ownerEmail을 적으면 그 주소로, 비우면 설치한 계정으로', () => {
  const a = makeEnv(); a.ctx.reportLastMonth(); assert.strictEqual(a.mails[0].to, 'owner@example.com');
  const b = makeEnv({ owner: 'boss@example.com' }); b.ctx.reportLastMonth(); assert.strictEqual(b.mails[0].to, 'boss@example.com');
});
test('testReportThisMonth: 이번 달 것으로 메일만 보내고 월별요약에는 안 적음', () => {
  const { ctx, sheets, mails, add } = makeEnv({ now: '2026-12-10T03:00:00Z' });
  add('2026-12-05', '원두', 3000); add('2026-11-05', '원두', 1000);
  const r = ctx.testReportThisMonth();
  assert.strictEqual(r.month, '2026-12'); assert.strictEqual(r.total, 3000); assert.strictEqual(mails.length, 1);
  assert.strictEqual(sheets['월별요약'].rows.length, 1);
  assert.strictEqual(ctx.reportLastMonth().month, '2026-11'); // 1일 실행은 막히지 않음
});
test('setupSalesReportTrigger: 여러 번 눌러도 매월 1일 8시(서울) 트리거 하나', () => {
  const { ctx, triggers } = makeEnv();
  ctx.setupSalesReportTrigger(); ctx.setupSalesReportTrigger();
  assert.strictEqual(triggers.length, 1);
  assert.deepStrictEqual([triggers[0].fn, triggers[0].monthDay, triggers[0].hour, triggers[0].tz], ['reportLastMonth', 1, 8, 'Asia/Seoul']);
});
test('다른 레시피 코드와 함수·상수 이름이 겹치지 않음', () => {
  const dir = path.join(__dirname, '../_includes/code');
  const names = (f) => [...fs.readFileSync(path.join(dir, f), 'utf8').matchAll(/^(?:function|const)\s+([A-Za-z_]+)/gm)].map((m) => m[1]);
  const mine = new Set(names('sales-monthly-report.gs'));
  for (const f of fs.readdirSync(dir).filter((f) => f !== 'sales-monthly-report.gs')) for (const x of names(f)) assert.ok(!mine.has(x), `${x} also in ${f}`);
});

// ---------- 2026-12-08 보안 점검(docs/recipes-security-review-20261208.md) 뒤에 더한 테스트 ----------
test("보안 F1: 장부의 품목 칸에 '='로 시작하는 글이 있어도 월별요약의 품목 순위 칸은 수식이 되지 않음", () => {
  const e = makeEnv();
  e.add('2026-11-03', "'=1+1", 50000); e.add('2026-11-04', '원두', 20000);
  e.ctx.reportLastMonth();
  const row = e.sheets['월별요약'].rows[1];
  assert.strictEqual(typeof row[4], 'string');
  assert.ok(row[4].startsWith('=1+1 50,000원'), row[4]);
});

console.log(`${n} tests passed`);
